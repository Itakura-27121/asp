<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名	　: meisai.asp
'*  版数	　: 001
'*  機能概要　: 検索結果画面表示・更新処理
'*  備考	　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'*          　: 2001/12/20 Ver 002 版数を002とする・ﾒﾆｭｰ部門をM_店舗ﾒﾆｭｰ部門からに変更・改ページ  by 宮城
'*          　: 2002/01/16 Ver 003 売価・原価を条件に追加  by 宮城
'*      　　　: 2007/07/18 Ver 004 更新条件から数量<>0を削除  by 山村
'*            : 2009/10/05 Rev 9.10.5 入力制御処理追加 By 鈴木
'*            : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'*            : 2012/05/09 Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
function CommandRedraw(xDisableFlg)
{
	var xintPhase
	xintPhase = 1
	if (xDisableFlg != '') {
		xintPhase = 0
	}
	
	parent.fraCommand.location.href="command.asp?hidCommandPhase=" + xintPhase + "&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>";
}
//フォーカスセット
function afSet_Focus()
{
	parent.fraMeisai.frmMeisai.txtSuryo0.focus();
}
function afKoushin_Chk()
{	
	//更新時入力項目チェック
	var i = 0;
	var n = document.frmMeisai.hidMenuCnt.value;
	var xObject;
	while(i < n)
	{
		xObject = document.frmMeisai.elements['txtSuryo' + i];
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (csFuncIsBlank(xObject,"数量")==false){return false;}
		if (csFuncToHankaku(xObject)==false){return false;}
		if (csFuncIsNumeric2(xObject,6,0)==false){return false;}
		if (afPluschk(xObject)==false){return false;}
		cfFormatNumber(xObject,6,0,1,false)
		
		if ((document.frmMeisai.elements['hidBaikaKin' + i].value!=0)==true){
			if ((xObject.value==0)==true){
				alert("数量を入力して下さい")
				xObject.focus();
				return false;}}
		i++
	}
	if(document.frmMeisai.hidPhase.value==2){
		if (confirm("更新しますか？")==false){
		document.frmMeisai.hidPhase.value=1;
		if (frmMeisai.txtSuryo0.disabled == false){frmMeisai.txtSuryo0.focus();return false;}else{return false}
	}}
	
	return true
}

function afChkKingaku(xObject, xObject2)
{
	if (csFuncIsBlank(xObject, "売価金額") == false) {
		xObject.value = '0';
		xObject2.value = '0';
		return false;
	}
	if (csFuncIsNumeric2(xObject, 9, 0) == false) {
		xObject.value = '0';
		xObject2.value = '0';
		return false;
	}
	return true;	
}
function afChange(xNumber,xBaika,xArari)
{
	afpreGoukei(xNumber);
	
	var xObject =  document.frmMeisai.elements['txtSuryo' + xNumber];		//数量
	var xGaku = cfChgStrToNum(document.frmMeisai.elements['hidBaika' + xNumber].value);	//売価
	var xGen = cfChgStrToNum(document.frmMeisai.elements['hidGenka' + xNumber].value);		//原価
	var gaku;	//売価金額
	var Cgaku	//カンマ付き売価金額
	var Suu;	//数量
	var Ara;	//粗利
	var Cara;	//カンマ付き粗利
	var Gen;	//原価金額
	
	// add-start 2009/10/09 By 鈴木 チェック前に隠し項目をクリア
	document.frmMeisai.elements['hidSuryo' + xNumber].value = '0';
	document.frmMeisai.elements['hidBaikaKin' + xNumber].value = '0';
	document.frmMeisai.elements['hidArari' + xNumber].value = '0';
	document.frmMeisai.elements['hidGenkaKin' + xNumber].value = '0'; 
	// add-end   2009/10/09 By 鈴木
	
	if (xObject.value == ''){xObject.value = 0;}
	xObject.value = cfChgStrToNum(xObject.value)
	if (csFuncIsBlank   (xObject, "数量") == false) {xObject.value = '0'; return false;}
	if (csFuncToHankaku (xObject)         == false) {xObject.value = '0'; return false;}
	if (csFuncIsNumeric2(xObject, 6, 0)   == false) {xObject.value = '0'; return false;}
	if (afPluschk       (xObject)         == false) {xObject.value = '0'; return false;}
	
	Suu = xObject.value;
	document.frmMeisai.elements['hidSuryo' + xNumber].value = Suu;	//数量(隠し)
	
	gaku = Number(xGaku) * Number(Suu);
	document.frmMeisai.elements['hidBaikaKin' + xNumber].value = gaku;  //売価金額(隠し)
	
	// add-start 2009/10/09 By 鈴木 売価額の桁数チェック
	if (("" + gaku).length > 9) {
		if (csFuncIsNumeric2(xObject, 0, 0) == false) {
			xObject.value = '0';
			document.frmMeisai.elements['hidSuryo' + xNumber].value = '0'
			document.frmMeisai.elements['hidBaikaKin' + xNumber].value = '0'
			return false;
		}
	}
	// add-end   2009/10/09 By 鈴木
	
	Cgaku = afCanma(gaku);
	<%if request("hidNyuryokuFlg") = 0 then%>
		xBaika.innerHTML = Cgaku;										//売価金額(カンマ付き)
	<%else%>
		xBaika.value = Cgaku
	<%end if%>
	
	Gen = Number(xGen) * Number(Suu);
	document.frmMeisai.elements['hidGenkaKin' + xNumber].value = Gen;     //原価金額(隠し)
	
	Ara = Number(gaku) - Number(Gen);									//粗利の計算
	
	document.frmMeisai.elements['hidArari' + xNumber].value = Ara;	//粗利(隠し)
	Cara  =afCanma(Ara);
	xArari.innerHTML = Cara;										//粗利(カンマ付き)
	
	cfFormatNumber(xObject,6,0,1,false)
	
	
	afGoukei(xNumber);
}
function afpreGoukei(xNumber)
{	//数量Change前処理
	if (document.frmMeisai.hidPhase.value==0){return true;}
	else{
	
	var Baika = document.frmMeisai.elements['hidBaikaKin' + xNumber].value;  //売価金額(隠し)
	var Arari = document.frmMeisai.elements['hidArari' + xNumber].value;	//粗利(隠し)
	var BaiGou = document.frmMeisai.hidBaikaG.value;
	var AraGou = document.frmMeisai.hidArariG.value;
	var Suryo = document.frmMeisai.elements['hidSuryo' + xNumber].value		//数量
	var SuGou = document.frmMeisai.hidSuryoG.value;
	
	BaiGou = Number(BaiGou) - Number(Baika);
	document.frmMeisai.hidBaikaG.value = BaiGou;

	AraGou = Number(AraGou) - Number(Arari);
	document.frmMeisai.hidArariG.value = AraGou;
	
	SuGou = Number(SuGou) - Number(Suryo);
	document.frmMeisai.hidSuryoG.value = SuGou;
	
	return true
	}
}
function afGoukei(xNumber)
{	//数量Change後処理
	var Baika = document.frmMeisai.elements['hidBaikaKin' + xNumber].value;  //売価金額(隠し)
	var Arari = document.frmMeisai.elements['hidArari' + xNumber].value;	//粗利(隠し)
	var BaiGou = document.frmMeisai.hidBaikaG.value;
	var AraGou = document.frmMeisai.hidArariG.value;
	var Suryo = document.frmMeisai.elements['hidSuryo' + xNumber].value		//数量
	var SuGou = document.frmMeisai.hidSuryoG.value;
	
	BaiGou = Number(BaiGou) + Number(Baika);
	document.frmMeisai.hidBaikaG.value = BaiGou;
	BaiGou = afCanma(BaiGou);
	midBaika.innerHTML = BaiGou;
	
	AraGou = Number(AraGou) + Number(Arari);
	document.frmMeisai.hidArariG.value = AraGou;
	AraGou = afCanma(AraGou);
	midArari.innerHTML = AraGou;
	
	SuGou = Number(SuGou) + Number(Suryo);
	document.frmMeisai.hidSuryoG.value = SuGou;
	SuGou = afCanma(SuGou);
	midSuryo.innerHTML = SuGou;
	
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
function afPluschk(xObject)
{
	//マイナス入力チェック
	//メッセージ表示・セットフォーカス
//	var xVal = xObject.value;
//	if(xVal<0)
//	{
//		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
//		if(xObject.disabled == false){
//			xObject.focus();
//		}
//		return false;
//	}
}
function afCanma(xNum)
{	
	/* カンマ編集を行う */
	var xNumeric;
	var v_point;
	var v_result = "";
	var v_offset = 0;
	
	if (xNum < 0){v_offset = 1;}		
	xNumeric = String(xNum);
	v_point = xNumeric.indexOf(".", 0);

	
	if (v_point >=0){
		v_result = xNumeric.substring(v_point, xNumeric.length);
		v_point = v_point - 1;
	} else {
		v_point = xNumeric.length - 1;
	}
		
	for (var i=v_point; i>=v_offset;){
		for (var j=0; j<3; j++){
			v_result = xNumeric.charAt(i--) + v_result;
			if (i < v_offset){break;}
		}
		if (j == 3){v_result = "," + v_result;}
	}
	if (xNum >= 0){}else{
		v_result = "-" + v_result
	}
	return(v_result);
	 
}
-->
</script>
<%
call cfFormatNumber				'カンマフォーマット

Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agintkbn 					'本部or店舗
Dim agstrDate					'対象日
Dim agstrDateF					'対象日FROM
Dim agstrSessionID
Dim agstrSysDate
Dim agintTenpo				    '店舗ﾃﾞｰﾀ
Dim agintMenuCd					'ﾒﾆｭｰ部門CD
Dim agstrSql
Dim apintKSFlg					'新規or更新判断
Dim agintMenuCnt
Dim agvalTblData()				'検索結果データ配列
Dim agvalMenuData()				'検索結果データ配列
Dim agvalUseTbl()				'更新時データ格納テーブル
Dim agintONFlg					'新規or更新
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agintKensakuHoko	'検索方向
Dim agstrMeisaiData		'明細データ
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ
dim agintPhase			
Dim agintHyojiKensu

'---ins-sta 2001/11/30 by にしむら
dim agHiSouriage				'A_日別売上F(総売上)
dim agHiJnuriage				'A_日別売上F(純売上)
dim agHiKei						'A_日別売上F(合計)
dim agHiKumisu					'A_日別売上F(組数)
dim agHiKyakusu					'A_日別売上F(客数)
dim agvalHedData()				'検索結果データ配列
dim apvalHedCnt					'検索結果データ
'---ins-end 2001/11/30

'*********************************** add-start Rev 9.10.5 By 鈴木 入力制御処理を追加
Dim apblnIsInputable	'入力可能ﾌﾗｸﾞ
'*********************************** add-end   Rev 9.10.5 By 鈴木

Dim agintNyuryokuFlg

call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintindex
Dim apError

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	If Getdate = False Then
		Call asErrorHTML(apintError)
		Exit Sub
	End If
	
	select case  request("hidPhase")
	case 0				'★★★★検索ボタン押下時★★★★
		'Wkテーブル作成処理
		if MakeWktable = false then exit sub

		'検索
		if GetWkDate = false then exit sub

		'WKテーブルの合計値取得
		if afWkGoukei = false then exit sub

		'HTML表示
		call SetHTML
	case 1				'★★★★ページボタン押下時★★★★
		'Wk更新データ取得
		call asGetWkKoushinData 
		
		'Wkテーブル更新処理
		if afWkKoushin = false then 
			call asErrorHTML(apintError)
			exit sub		
		end if
		'検索
		if GetWkDate = false then exit sub
		
		'WKテーブルの合計値取得
		if afWkGoukei = false then exit sub

		'HTML表示
		call SetHTML
	case 2				'★★★★更新ボタン押下時★★★★		
		
		'Wk更新データ取得
		call asGetWkKoushinData 
		'Wkテーブル更新処理
		if afWkKoushin = false then exit sub		
		
		'データベース接続
		if not(cfConnectDatabase) then		
			call asErrorHTML(SQL_NG)
			exit sub
		end if	
		'既存データの検索
		if afSelect = false then exit sub
				
		'ﾄﾗﾝｻﾞｸｼｮﾝ
		objConn.BeginTrans					
		
		for apintindex = 0 to 2
			select case apintindex
			case 0
				'既存データの削除
				apError = afDelete
			case 1
				'WKからデータ取得
				apError = afKoushinData
			case 2
				'データ登録
				apError = afKoushin
			end select
		
			if apError = false then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans		
				'接続解除
				call cfCloseDatabase		
				exit sub
			end if 
		next
		
		'ｺﾐｯﾄ
		objConn.CommitTrans							
		'接続解除
		call cfCloseDatabase			
		
		'メッセージHTML表示
		call asEndHTML(3)
	end select
	
end sub

Function Getdate
'************************************************************************
'*  関数名　　: sub Getdate() 
'*  版数　　　: 001
'*  機能概要　: 検索条件格納処理
'*  引数　　　: 無し
'*  戻り値　　:
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*          　: 2009/10/05 Ver 002 入力制御処理を追加 by 鈴木
'*            : 2009/10/26 Ver 003 入力可能時刻による制御を追加 by 鈴木
'************************************************************************
	Dim apstrDateY
	Dim apstrDateM
	Dim apstrDateD
	
	Getdate = False

	aglngKigyoCd = Request("hidKigyoCd")
	agintkbn = request("hidkbn")									'本・支店区分
	if agintkbn = 1 then  '本部
		agintTenpo = request("selTenpo")
	else				  '店舗
		agintTenpo = request("hidTenpoData")
	end if
	agintMenuCd = request("selMenu")								'ﾒﾆｭｰ部門CD
	apstrDateY = request("Taisyo_Year")								'yyyy		
	apstrDateM = request("Taisyo_Month")							'mm
	apstrDateD = request("Taisyo_Day")								'dd
	agstrDate = apstrDateY & "/" & apstrDateM & "/" & apstrDateD	'売上日
	agstrSessionID	= Request("hidSessionID")						'セッションID
	agstrSysDate	= Request("hidSysDate")							'作成日付
	agintKensakuHoko = Request("hidKensakuHoukou")					'検索方向
	agintPhase		= Request("hidPhase")							'フェイズ(0:検索 1:改ページ 2:更新)
	agintRcdNum		= cint(Request("hidRcdNumber"))					'検索開始位置
	agintHyojiKensu = request("selKensu")							'表示件数
	agintNyuryokuFlg = request("hidNyuryokuFlg")

'*********************************** add-start Ver002 By 鈴木 入力制御処理を追加
	Dim xintDataCnt
	Dim xarrData()
	
	'仮に入力可能としておく
	apblnIsInputable = True
	
	If (agintkbn <> 1) Then
		'店舗ﾛｸﾞｲﾝの場合
		agstrSql = ""
		agstrSql = agstrSql & "SELECT 入力制御区分"
		agstrSql = agstrSql & "     , 入力制御日数"
		agstrSql = agstrSql & "     , IsNull(入力可能時刻, '00:00')"
		agstrSql = agstrSql & "  FROM M_企業修正"
		agstrSql = agstrSql & " WHERE 企業CD = " & aglngKigyoCd
		Select Case cfMkArraySearchData(agstrSql, xintDataCnt, xarrData, True)
			Case SQL_NG
				'エラー
				Call csOutputLogTxt(Err.number, "Getdate(meisai.asp):" & Err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
				'検索データ無し時、処理無し
			Case SQL_SUCCESS
				'入力制御設定があり、制御されるべき場合は入力可能としない
				If (CInt(xarrData(0, 0)) = 1) Then
					Dim xstrTempTime
					xstrTempTime = Format(DateAdd("d", CInt(xarrData(1,0)), agstrDate),"YYYY/MM/DD") & " " & xarrData(2,0)
					If xstrTempTime  < left(cfSetdatetime(),16) Then
						apblnIsInputable = False
					End If
				End If
		End Select
	End If
'*********************************** add-end   Ver002 By 鈴木
	'正常終了
	Getdate = True
End Function

function afSelect
'************************************************************************
'*  関数名　　: function afSelect() 
'*  版数　　　: 001
'*  機能概要　: 既存データの検索
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: 処理終了メッセージ用
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintTemp
Dim aparrTemp()

	afSelect = false
	
	agstrsql = "select 企業CD from A_日別ﾒﾆｭｰF where 企業CD = " & aglngkigyocd & " AND " _
			 & "店舗CD = " & agintTenpo & " AND 売上日 = '"& agstrDate & "'"
	if agintMenuCd <> "NOSELECT" then
		agstrsql = agstrsql & " AND ﾒﾆｭｰ部門CD = " & agintMenuCd 
	end if
	
	select case cfMkArraySearchData(agstrSql,apintTemp,aparrTemp,false)	'検索データの取得
	case SQL_NG
		Call csOutputLogTxt(Err.number, "afSelect(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE		
		agintONFlg = 0
	case SQL_SUCCESS
		agintONFlg = 1
	end select
	
	afSelect = true
end function

function afDelete
'************************************************************************
'*  関数名　　: function afDelete() 
'*  版数　　　: 001
'*  機能概要　: 既存データの削除
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	afDelete = false
	
	agstrsql = "delete from A_日別ﾒﾆｭｰF where 企業CD = " & aglngkigyocd & " AND " _
			 & "店舗CD = " & agintTenpo & " AND 売上日 = '"& agstrDate & "'"
	if agintMenuCd <> "NOSELECT" then
		agstrsql = agstrsql & " AND ﾒﾆｭｰ部門CD = " & agintMenuCd 
	end if
	
	if cfExecSql(agstrsql) = false then
		Call csOutputLogTxt(Err.number, "afDelete(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	afDelete = true
	
end function

function afKoushinData
'************************************************************************
'*  関数名　　: function afKoushinData() 
'*  版数　　　: 001
'*  機能概要　: WKからデータ取得(更新登録時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2007/07/18 Ver 002 数量<>0を条件から削除  by 山村
'************************************************************************
Dim apintTemp
Dim apSysDate

	'ｼｽﾃﾑ日付取得
	apSysDate=cfSetDatetime()
	
	afKoushinData = false
	
	agstrsql = " select " & aglngKigyoCd & "," & agintTenpo & ",'" & agstrDate & "',ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD," & _
			   " case when ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 is null then '' else ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 end, " & _
			   " case when ﾒﾆｭｰ部門名称 is null then '' else ﾒﾆｭｰ部門名称 end, " & _
			   " case when ﾒﾆｭｰ名称 is null then '' else ﾒﾆｭｰ名称 end ," & _
			   " 数量,売価,原価,売価金額,原価金額,'" & Session("LogonID") & "','" & apSysDate & "' " & _
			   " from WA_日別ﾒﾆｭｰ where SESSIONID = " & agstrSessionID & " AND 作成日時 = '" & agstrSysDate & "' " '& _
	'		   " AND 数量 <> 0 "
	select case cfMkArraySearchData(agstrSql,apintTemp,agvalUseTbl,false)	'検索データの取得
	case SQL_NG
		Call csOutputLogTxt(Err.number, "afDelete(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
		call asEndHTML(2)	'必要なデータが存在しない
		exit function
	end select
	afKoushinData = true
	
end function

function afKoushin
'************************************************************************
'*  関数名　　: function afKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2007/07/18 Ver 002 数量<>0のデータのみ更新するように修正  by 山村
'*            : 2012/05/09 Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintidx
Dim apSysDate

	'ｼｽﾃﾑ日付取得
	apSysDate=cfSetDatetime()
	
	afKoushin  = false
	
	for apintidx = 0 to ubound(agvalUseTbl,2)
		if agvalUseTbl(0,apintidx) <> "" then
			if ccur(agvalUseTbl(9,apintidx))<>0 then
				agstrSQL = "insert into A_日別ﾒﾆｭｰF (企業CD,店舗CD,売上日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称,数量," _
						 & "売価,原価,売価金額,原価金額,ﾕｰｻﾞID,更新日付) VALUES (" & agvalUseTbl(0,apintidx) & "," & agvalUseTbl(1,apintidx) & ",'" & agvalUseTbl(2,apintidx) & "'," _
						 & "" & agvalUseTbl(3,apintidx) & "," & agvalUseTbl(4,apintidx) & ",'" & agvalUseTbl(5,apintidx) & "','" & agvalUseTbl(6,apintidx) & "'," _
						 & "'" & agvalUseTbl(7,apintidx) & "','" & agvalUseTbl(8,apintidx) & "'," & agvalUseTbl(9,apintidx) & "," & agvalUseTbl(10,apintidx) & "," _
						 & "" & agvalUseTbl(11,apintidx) & "," & agvalUseTbl(12,apintidx) & "," & agvalUseTbl(13,apintidx) & "," _
						 & "'" & agvalUseTbl(14,apintidx) & "','" & apSysDate & "')"
		
				if cfExecSql(agstrSQL) = false then
					Call csOutputLogTxt(Err.number, "afKoushin(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
					call asErrorHTML(SQL_NG)
					exit for
				end if
			end if
		end if
	next
	
	afKoushin  = true
	
end function

sub asGetWkKoushinData
'************************************************************************
'*  関数名　　: sub asGetWkKoushinData() 
'*  版数　　　: 001
'*  機能概要　: データ取得(改ページ時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintidx
	
	agintMenuCnt = request("hidMenuCnt")			'ﾒﾆｭｰ数取得
	agstrDate = request("hidDate")					'対象日付
	agintTenpo = request("hidTenpo")				'店舗CD
	agHiSouriage = request("hidHiSouriage")			'売上日報総売上
	agHiJnuriage = request("hidHiJnuriage")			'売上日報純売上
	agHiKei = request("hidHiKei")					
	
	redim preserve agvalUseTbl(13,agintMenuCnt-1)
	for apintidx = 0 to agintMenuCnt-1
			agvalUseTbl(0,apintidx) = agstrSessionID							'セッションID
			agvalUseTbl(1,apintidx) = agstrSysDate								'作成日付
			agvalUseTbl(3,apintidx) = request("hidGroupCd" & apintidx & "")		'ｸﾞﾙｰﾌﾟCD
			agvalUseTbl(4,apintidx) = request("hidBumonCd" & apintidx & "")		'ﾒﾆｭｰ部門CD
			agvalUseTbl(5,apintidx) = request("hidMenuCd" & apintidx & "")		'ﾒﾆｭｰCD
			agvalUseTbl(6,apintidx) = request("hidGroupNm" & apintidx & "")		'ｸﾞﾙｰﾌﾟ名称
			agvalUseTbl(7,apintidx) = request("hidBumonNm" & apintidx & "")		'部門名称
			agvalUseTbl(8,apintidx) = request("hidMenuNm" & apintidx & "")		'ﾒﾆｭｰ名称
			agvalUseTbl(9,apintidx) = request("hidSuryo" & apintidx & "")		'数量
			agvalUseTbl(10,apintidx) = request("hidBaika" & apintidx & "")		'売価
			agvalUseTbl(11,apintidx) = request("hidGenka" & apintidx & "")		'原価
			agvalUseTbl(12,apintidx) = request("hidBaikaKin" & apintidx & "")	'売価金額
			agvalUseTbl(13,apintidx) = request("hidGenkaKin" & apintidx & "")	'原価金額
	next
	
end sub


function afWkKoushin
'************************************************************************
'*  関数名　　: function afWkKoushin() 
'*  版数　　　: 001
'*  機能概要　: Wkテーブル更新登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2002/01/16 Ver 002 売価・原価を更新条件に変更  by 宮城
'*            : 2012/05/09 Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
	Dim apintidx
	
	afWkKoushin  = false
	IF cfConnectDatabase = FALSE then
		EXIT FUNCTION
	END IF
	for apintidx = 0 to ubound(agvalUseTbl,2)
		if agvalUseTbl(0,apintidx) <> "" then
			agstrsql = "UPDATE WA_日別ﾒﾆｭｰ SET " & _
					   "数量=" & agvalUseTbl(9,apintidx) & "," & _ 
					   "売価金額=" & agvalUseTbl(12,apintidx) & "," & _ 
					   "原価金額=" & agvalUseTbl(13,apintidx) & " " & _ 
					   "WHERE SESSIONID = " & agstrSessionID & " " & _
					   "AND 作成日時 = '" & agstrSysDate & "' " & _
					   "AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agvalUseTbl(3,apintidx) & " " & _
					   "AND ﾒﾆｭｰ部門CD = " & agvalUseTbl(4,apintidx) & " " & _
					   "AND ﾒﾆｭｰCD = '" & agvalUseTbl(5,apintidx) & "' " & _
					   "AND IsNull(ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, '') = '" & agvalUseTbl(6,apintidx) & "' " & _
					   "AND IsNull(ﾒﾆｭｰ部門名称, '') = '" & agvalUseTbl(7,apintidx) & "' " & _
					   "AND ﾒﾆｭｰ名称 = '" & agvalUseTbl(8,apintidx) & "' " & _
					   "AND 売価 =" & agvalUseTbl(10,apintidx) & " " & _ 
					   "AND 原価 =" & agvalUseTbl(11,apintidx) 
			select case cfExecSql(agstrSQL)
			case false
				Call csOutputLogTxt(Err.number, "afWkKoushin(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
				call cfCloseDatabase 
				apintError = SQL_NG
				exit FUNCTION
			end select
		end if
	next
	call cfCloseDatabase 

	afWkKoushin  = true

end function

function GetWkDate()
'************************************************************************
'*  関数名　　: function GetWkDate() 
'*  版数　　　: 001
'*  機能概要　: Wkテーブルデータの検索()
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintSerCnt
	Dim apintSerData()
	GetWkDate = false
	agstrsql = " SELECT * FROM WA_日別ﾒﾆｭｰ WHERE SESSIONID = " & agstrSessionID & " and 作成日時= '" & agstrSysDate &"' " & _
			   " ORDER BY ﾒﾆｭｰCD asc"
	
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,true)
	select case agintResultFlg
	case SQL_DATA_NONE			'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_DATA_DEL			'他ユーザからのデータ削除時の処理
		call asErrorHTML(SQL_DATA_DEL)
		exit function
	case SQL_NG
		Call csOutputLogTxt(Err.number, "GetWkDate(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end select

	GetWkDate = true
end function

function afWkGoukei()
'************************************************************************
'*  関数名　　: function afWkGoukei() 
'*  版数　　　: 001
'*  機能概要　: Wkテーブルデータの合計値取得()
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintTemp

	afWkGoukei = false
	
	agstrsql = " SELECT " & _
			   " CASE WHEN SUM(数量) IS NULL THEN 0 ELSE SUM(数量) END AS 数量の合計," & _
			   " CASE WHEN SUM(売価金額) IS NULL THEN 0 ELSE SUM(売価金額) END AS 売価金額の合計," & _
			   " CASE WHEN SUM(原価金額) IS NULL THEN 0 ELSE SUM(原価金額) END AS 原価金額の合計 " & _
			   " FROM WA_日別ﾒﾆｭｰ " & _
			   " WHERE SESSIONID = " & agstrSessionID & " " & _
			   " AND 作成日時= '" & agstrSysDate & "' "
			   	
	select case cfMkArraySearchData(agstrSql,apintTemp,agvalMenuData,TRUE)	'検索データの取得
	case SQL_NG
		Call csOutputLogTxt(Err.number, "afWkGoukei(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE		
		call asErrorHTML(SQL_DATA_NONE)	
		exit function
	end select

	afWkGoukei = true

end function


function MakeWktable
'************************************************************************
'*  関数名　　: function MakeWktable() 
'*  版数　　　: 001
'*  機能概要　: Wkテーブル格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　: 初回限定
'*  更新履歴　: 2001/12/21 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2002/01/16 Ver 002 売価・原価を条件に追加  by 宮城
'************************************************************************
Dim apintIdx
Dim apintindex
Dim apintSerData()
Dim apintSerCnt
Dim apintCnt
Dim apintMGC
Dim apintTemp
Dim apTempTbl()

	agstrSessionID = session.SessionID
	agstrSysDate = cfSetdatetime()				'作成日付
	
	MakeWktable = false
	agstrsql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,"
    agstrsql = agstrsql & "CASE WHEN A件数 IS NULL THEN 0 ELSE A件数 END,"
    agstrsql = agstrsql & "CASE WHEN B件数 IS NULL THEN 0 ELSE B件数 END "
    agstrsql = agstrsql & "FROM M_店舗 "
    agstrsql = agstrsql & "LEFT JOIN ("
    agstrsql = agstrsql & "SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰCD) AS A件数 FROM M_店舗ﾒﾆｭｰ GROUP BY 企業CD,店舗CD"
    agstrsql = agstrsql & ") AS M_店舗ﾒﾆｭｰ ON "
    agstrsql = agstrsql & "M_店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD AND "
    agstrsql = agstrsql & "M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
    agstrsql = agstrsql & "LEFT JOIN "
    agstrsql = agstrsql & "(SELECT M_店舗.企業CD,M_店舗.店舗CD,COUNT(M_ﾒﾆｭｰ.ﾒﾆｭｰCD) AS B件数 "
    agstrsql = agstrsql & "FROM M_店舗 INNER JOIN M_ﾒﾆｭｰ ON "
    agstrsql = agstrsql & "M_店舗.企業CD = M_ﾒﾆｭｰ.企業CD AND "
    agstrsql = agstrsql & "M_店舗.業態CD = M_ﾒﾆｭｰ.業態CD "
    agstrsql = agstrsql & "GROUP BY M_店舗.企業CD,M_店舗.店舗CD "
    agstrsql = agstrsql & ") AS M_ﾒﾆｭｰ ON "
    agstrsql = agstrsql & "M_店舗.企業CD = M_ﾒﾆｭｰ.企業CD AND "
    agstrsql = agstrsql & "M_店舗.店舗CD = M_ﾒﾆｭｰ.店舗CD "
    agstrsql = agstrsql & "WHERE M_店舗.企業CD = " & aglngkigyocd & " AND M_店舗.店舗CD = " & agintTenpo
	if cfMkArraySearchData(agstrSql,apintTemp,apTempTbl,TRUE) = SQL_NG then
		Call csOutputLogTxt(Err.number, "MakeWktable(meisai.asp):" & Err.Description & "【SQL】" & agstrsql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if

	if cfConnectDatabase = FALSE then
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	agstrsql = "INSERT INTO WA_日別ﾒﾆｭｰ ("
	agstrsql = agstrsql & "SESSIONID,作成日時,企業CD,"
	agstrsql = agstrsql & "店舗CD,売上日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
	agstrsql = agstrsql & "ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称,"
	agstrsql = agstrsql & "数量,売価,原価,売価金額,原価金額)"
	agstrsql = agstrsql & " SELECT * FROM ("
	agstrsql = agstrsql & " SELECT " & agstrSessionID & " as SESSIONID,'" & agstrSysDate &"' as 作成日時,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.企業CD ELSE A_日別ﾒﾆｭｰF.企業CD END as 企業CD,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.店舗CD ELSE A_日別ﾒﾆｭｰF.店舗CD END as 店舗CD,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN '" & agstrDate & "' ELSE A_日別ﾒﾆｭｰF.売上日 END as 売上日,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END as ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰ部門CD ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD END as ﾒﾆｭｰ部門CD,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰCD ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD END as ﾒﾆｭｰCD,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 END as ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰ部門名称 ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 END as ﾒﾆｭｰ部門名称,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰ名称 ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称 END as ﾒﾆｭｰ名称,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE A_日別ﾒﾆｭｰF.数量 END as 数量,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.売価 ELSE A_日別ﾒﾆｭｰF.売価 END as 売価,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.原価 ELSE A_日別ﾒﾆｭｰF.原価 END as 原価,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE A_日別ﾒﾆｭｰF.売価金額 END as 売価金額,"
	agstrsql = agstrsql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE A_日別ﾒﾆｭｰF.原価金額 END as 原価金額 "
	agstrsql = agstrsql & " FROM (SELECT * FROM A_日別ﾒﾆｭｰF "
	agstrsql = agstrsql & " WHERE A_日別ﾒﾆｭｰF.企業CD = " & aglngkigyocd & " AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.店舗CD = " & agintTenpo & " AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.売上日 = '" & agstrDate & "') AS A_日別ﾒﾆｭｰF "
	agstrsql = agstrsql & " FULL OUTER JOIN "
	
	if apTempTbl(2,0) <> 0 then
		agstrsql = agstrsql & " (SELECT "
		agstrsql = agstrsql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
		agstrsql = agstrsql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 IS NULL THEN '' ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ.* "
		agstrsql = agstrsql & " FROM ( "
		agstrsql = agstrsql & " SELECT "
		agstrsql = agstrsql & " 企業CD,店舗CD,ﾒﾆｭｰCD,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新売価 ELSE 売価 END AS 売価,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新原価 ELSE 原価 END AS 原価 "
		agstrsql = agstrsql & " FROM "
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ "
		agstrsql = agstrsql & " WHERE 終了日 >= '" & agstrDate & "' AND "
		agstrsql = agstrsql & " 予約日 <= '" & agstrDate & "') AS M_店舗ﾒﾆｭｰ "
		agstrsql = agstrsql & " LEFT JOIN M_店舗ﾒﾆｭｰ部門 "
		agstrsql = agstrsql & " LEFT JOIN (SELECT 店舗CD,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.* FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
		agstrsql = agstrsql & " INNER JOIN M_店舗 ON M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD) AS M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
		agstrsql = agstrsql & " ON "
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ部門.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD AND "
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ部門.店舗CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.店舗CD AND "
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
		agstrsql = agstrsql & " ON "
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD AND "
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD AND "
		agstrsql = agstrsql & " M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD) AS M_ﾒﾆｭｰ総合 "
	else
		agstrsql = agstrsql & " (SELECT M_店舗.店舗CD,M_ﾒﾆｭｰ総合.* "
		agstrsql = agstrsql & " FROM "
		agstrsql = agstrsql & " M_店舗 "
		agstrsql = agstrsql & " INNER JOIN "
		agstrsql = agstrsql & " (SELECT "
		agstrsql = agstrsql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
		agstrsql = agstrsql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 IS NULL THEN '' ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 END AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
		agstrsql = agstrsql & " M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
		agstrsql = agstrsql & " M_ﾒﾆｭｰ.* "
		agstrsql = agstrsql & " FROM ( "
		agstrsql = agstrsql & " SELECT "
		agstrsql = agstrsql & " 企業CD,業態CD,ﾒﾆｭｰCD,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END AS ﾒﾆｭｰ名称,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD END AS ﾒﾆｭｰ部門CD,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新売価 ELSE 売価 END AS 売価,"
		agstrsql = agstrsql & " CASE WHEN 新予約日 <= '" & agstrDate & "' THEN 新原価 ELSE 原価 END AS 原価 "
		agstrsql = agstrsql & " FROM "
		agstrsql = agstrsql & " M_ﾒﾆｭｰ "
		agstrsql = agstrsql & " WHERE 終了日 >= '" & agstrDate & "' AND "
		agstrsql = agstrsql & " 予約日 <= '" & agstrDate & "') AS M_ﾒﾆｭｰ "
		agstrsql = agstrsql & " LEFT JOIN M_ﾒﾆｭｰ部門 "
		agstrsql = agstrsql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
		agstrsql = agstrsql & " ON "
		agstrsql = agstrsql & " M_ﾒﾆｭｰ部門.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD AND "
		agstrsql = agstrsql & " M_ﾒﾆｭｰ部門.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD AND "
		agstrsql = agstrsql & " M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
		agstrsql = agstrsql & " ON "
		agstrsql = agstrsql & " M_ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ部門.企業CD AND "
		agstrsql = agstrsql & " M_ﾒﾆｭｰ.業態CD = M_ﾒﾆｭｰ部門.業態CD AND "
		agstrsql = agstrsql & " M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD) AS M_ﾒﾆｭｰ総合 "
		agstrsql = agstrsql & " ON "
		agstrsql = agstrsql & " M_店舗.企業CD = M_ﾒﾆｭｰ総合.企業CD AND "
		agstrsql = agstrsql & " M_店舗.業態CD = M_ﾒﾆｭｰ総合.業態CD "
		agstrsql = agstrsql & " ) AS M_ﾒﾆｭｰ総合 " 
	end if
	agstrsql = agstrsql & " ON "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.企業CD = M_ﾒﾆｭｰ総合.企業CD AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.店舗CD = M_ﾒﾆｭｰ総合.店舗CD AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰ総合.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD AND "
'	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = M_ﾒﾆｭｰ総合.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD = M_ﾒﾆｭｰ総合.ﾒﾆｭｰ部門CD AND "
'	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 = M_ﾒﾆｭｰ総合.ﾒﾆｭｰ部門名称 AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD = M_ﾒﾆｭｰ総合.ﾒﾆｭｰCD AND "
'	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称 = M_ﾒﾆｭｰ総合.ﾒﾆｭｰ名称 AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.売価 = M_ﾒﾆｭｰ総合.売価 AND "
	agstrsql = agstrsql & " A_日別ﾒﾆｭｰF.原価 = M_ﾒﾆｭｰ総合.原価 "
	agstrsql = agstrsql & " ) AS AM_ﾒﾆｭｰ "
	agstrsql = agstrsql & " WHERE AM_ﾒﾆｭｰ.企業CD = " & aglngkigyocd & " AND "
	agstrsql = agstrsql & " AM_ﾒﾆｭｰ.店舗CD = " & agintTenpo & " AND "
	agstrsql = agstrsql & " AM_ﾒﾆｭｰ.売上日 = '" & agstrDate & "'"
	if agintMenuCd <> "NOSELECT" then
		agstrsql = agstrsql & " AND AM_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = " & agintMenuCd
	END IF

	select case cfExecSql(agstrSql)
	case FALSE
		Call csOutputLogTxt(Err.number, "MakeWktable(meisai.asp):" & Err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		call cfCloseDatabase 
		call asErrorHTML(999)
		exit function
	case true	'必要なﾃﾞｰﾀがあった場合
		call cfCloseDatabase 
	end select

	'見出しに日報情報を表示
	call asMakeHedSQL()									'SQL文作成(A_日別売上F)

	select case cfMkArraySearchData(agstrSql,apvalHedCnt,agvalHedData,True)		'検索データの取得
	case SQL_NG			'エラー
		Call csOutputLogTxt(Err.number, "MakeWktable(meisai.asp):" & Err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_SUCCESS
		agHiSouriage = agvalHedData(0,0)				'A_日別売上F(総売上)
		agHiJnuriage = agvalHedData(1,0)				'A_日別売上F(純売上)
		agHiKei		 = agvalHedData(2,0)				'A_日別売上F(合計)
	case else
		agHiSouriage = 0
		agHiJnuriage = 0
		agHiKei	     = 0
	end select	
	'---ins-end 2001/11/30 
	
	MakeWktable = true
	
end function

sub asMakeHedSQL
'************************************************************************
'*  関数名　　: Sub asMakeHedSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理(A_日別売上F)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by にしむら
'************************************************************************
	agstrSql = "SELECT 総売上,純売上,純売上 + 消費税 - 内税消費税 AS 合計" _
			 & " FROM A_日別売上F" _ 
			 & " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD =" & agintTenpo _
			 & " AND 売上日='" & agstrDate & "';"
end sub

function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成(検索結果)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*          　: 2001/12/25 Ver 002 版数を002とする・改ページ＆レイヤー追加  by 宮城
'*          　: 2009/10/05 Ver 003 入力制御処理を追加 by 鈴木
'************************************************************************
	Dim i
	dim apintIdx
	dim dateF
	dim apintIndex
	DIM aplngSuryo
	Dim aplngBaika
	Dim aplngArari%>
	<body onload="CommandRedraw('<%If Not apblnIsInputable Then Response.Write("0") End If%>');<%If apblnIsInputable Then%>afSet_Focus();<%End If%>">
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp?hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>">
	<center>
	<table   height=100%  width="783px">
	<tr height=150px><td>
	<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1; overflow: no; ALIGN: center; top: 5px;">
	<!--ページ検索部-->
<% 
		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
					<TR><TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
					<TD width=50%>
						<input name="selPage" value="1" type="hidden">
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = SELL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = SELL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = SELL_TABLE_BORDERCOLORLIGHT %>>
								
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
						</TABLE>	
					</TD>
					<TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
					</TR>
				</TABLE>			
<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
					<TR>
					<TD  width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></TD>
					<TD width=50% align=center>
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = SELL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = SELL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = SELL_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					</TR>
				</TABLE>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
					<TR><TD width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					  		onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();}"></TD>
					<TD width=50% align=center>
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = SELL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = SELL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = SELL_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					<TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></TD></TR>
				</TABLE>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1" width=100%>
					<TR><TD width=25% align=right><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
					<TD width=50% align=center>
						<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
							   bordercolor		=<% = SELL_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = SELL_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = SELL_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD><TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="if (afKoushin_Chk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();}"></TD>
					</TR>
				</TABLE>			
<%	
		end select
%>		<!--日報情報-->
		<% '---ins-sta 2001/11/30 by にしむら%>
		<table  WIDTH="760px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td align="center" width="16%" rowspan="2" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">売上日報</font></td>
				<td align="center" width="28%"   bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">総売上</font></td>
				<td align="center" width="28%"  bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">純売上</font></td>
				<td align="center" width="28%"  bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">合計</font></td>
			</tr>
			<tr align="right" height="20px">
				<td bgcolor="<% = SELL_TABLE_FIELD %>"  nowrap><% = FormatNumber(agHiSouriage,0,,-1) %></td>
				<td bgcolor="<% = SELL_TABLE_FIELD %>"  nowrap><%=FormatNumber(agHiJnuriage,0,,-1)%></td>
				<td bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(agHiKei,0,,-1) %></td>
			</tr>
		</table>
		<% '---ins-end 2001/11/30 %>
		<!--見出し部-->
		<table WIDTH="760px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr height="27px">
				<td width="110px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">メニューコード</font></td>
				<td width="190px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">メニュー名称</font></td>
				<td width="70px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売価</font></td>
				<td width="70px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">原価</font></td>
				<td width="70px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">数量</font></td>
				<%If apblnIsInputable Then%>
				<td width="70px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売価金額</font></td>
				<td width="50px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<input type="button" onclick="MovePage(frmMeisai.selPage.value);frmMeisai.hidNyuryokuFlg.value=1;frmMeisai.submit();" 
				       value="入力" id=button1 name=button1>
				</td>
				<%Else%>
				<td width="120px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2" nowrap><font color="white">売価金額</font></td>
				<%End If%>
				<td width="120px"align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">粗利</font></td>
			</tr>
			<tr>
				<td align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="4" nowrap><font color="white" >合計</font></td>
				<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>
					<label id="midSuryo"><%=formatnumber(agvalMenuData(0,0),0,-1,0,-1)%></label></td>
				<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap colspan="2">
					<label id="midBaika"><%=formatnumber(agvalMenuData(1,0),0,-1,0,-1)%></label></td>
				<td align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>
					<label id="midArari"><%=formatnumber(ccur(agvalMenuData(1,0)) - ccur(agvalMenuData(2,0)),0,-1,0,-1)%></label></td>
			</tr>
		</table>
	</div></td></tr>
	<tr><td>
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; ALIGN: center; top: 127px;">
	<!--明細部-->
	<table WIDTH="760px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<%apintIndex = 0 
		for apintidx = 0 to ubound(agvalTblData,2)%>		
				<tr height="17px">
					<td width="110px" height="17px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
						<label id="txtMenuCd<%=apintidx%>" ><%=agvalTblData(7,apintIdx)%></label>
					</td>
					<td width="190px" height="17px" align="left" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
						<label id="txtMenuNm<%=apintidx%>" ><%=agvalTblData(10,apintIdx)%></label>&nbsp
					</td>
					<td width="70px" height="17px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
						<label id="txtBaika<%=apintidx%>" ><%=formatnumber(agvalTblData(12,apintIdx),0,-1,0,-1)%></label>
					</td>
					<td width="70px" height="17px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
						<label id="txtGenka<%=apintidx%>" ><%=formatnumber(agvalTblData(13,apintIdx),0,-1,0,-1)%></label>
					</td>
					<td width="70px" height="17px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" style="text-align:right" nowrap>					
						<%If apblnIsInputable Then%>
						<input type=text onchange="if(afChange(<%=apintidx%>,txtBaikagaku<%=apintidx%>,txtArari<%=apintidx%>) == false){this.onchange();};" maxlength="8" style="width:100%;height:20px;text-align:right" name="txtSuryo<%=apintIndex%>" value="<%=formatNumber(agvalTblData(11,apintIdx),0,-1,0,-1)%>"></input>
						<%Else%>
						<%=formatNumber(agvalTblData(11,apintIdx),0,-1,0,-1)%>
						<INPUT type="hidden" name="txtSuryo<%=apintIndex%>" value="<%=formatNumber(agvalTblData(11,apintIdx),0,-1,0,-1)%>">
						<%End If%>
					</td>
					<td width="120px" colspan="2" height="17px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<%if agintNyuryokuFlg = 0 then%>
						<label id="txtBaikagaku<%=apintidx%>" ><%=formatnumber(agvalTblData(14,apintIdx),0,-1,0,-1)%></label>
					<%else%>
						<input type=text onchange="document.frmMeisai.hidBaikaKin<%=apintidx%>.value=cfChgStrToNum(this.value);
												   if (afChkKingaku(this, document.frmMeisai.hidBaikaKin<%=apintidx%>)){
												   afpreGoukei(<%=apintidx%>);
												   this.value=afCanma(cfChgStrToNum(this.value));
												   afGoukei(<%=apintidx%>);}" 
						 maxlength="12" style="width:100%;height:20px;text-align:right" name="txtBaikagaku<%=apintIndex%>" value="<%=formatnumber(agvalTblData(14,apintIdx),0,-1,0,-1)%>"></input>
					<%end if%>
					</td>
					<td width="120px" height="17px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
						<label id="txtArari<%=apintidx%>" ><%=cfKanmaformat(ccur(agvalTblData(14,apintIdx))-ccur(agvalTblData(15,apintIdx)))%></label>
					</td>
				</tr>
		<%apintIndex = apintIndex + 1
		next
	%></table>
		</div></td></tr></table></center>
		<%
		for apintidx = 0 to ubound(agvalTblData,2)%>
			<input type="hidden" name="hidGroupCd<%=apintidx%>"  value="<%=agvalTblData(5,apintIdx)%>">
			<input type="hidden" name="hidBumonCd<%=apintidx%>"  value="<%=agvalTblData(6,apintIdx)%>">
			<input type="hidden" name="hidMenuCd<%=apintidx%>"  value="<%=agvalTblData(7,apintIdx)%>">
			<input type="hidden" name="hidGroupNm<%=apintidx%>"  value="<%=agvalTblData(8,apintIdx)%>">
			<input type="hidden" name="hidBumonNm<%=apintidx%>"  value="<%=agvalTblData(9,apintIdx)%>">
			<input type="hidden" name="hidMenuNm<%=apintidx%>"  value="<%=agvalTblData(10,apintIdx)%>">
			<input type="hidden" name="hidSuryo<%=apintidx%>"  value="<%=agvalTblData(11,apintIdx)%>">
			<input type="hidden" name="hidBaika<%=apintidx%>"  value="<%=agvalTblData(12,apintIdx)%>">
			<input type="hidden" name="hidGenka<%=apintidx%>"  value="<%=agvalTblData(13,apintIdx)%>">
			<input type="hidden" name="hidGenkaKin<%=apintidx%>"  value="<%=ccur(agvalTblData(15,apintIdx))%>">
			<input type="hidden" name="hidBaikaKin<%=apintidx%>"  value="<%=ccur(agvalTblData(14,apintIdx))%>">
			<input type="hidden" name="hidArari<%=apintidx%>"  value="<%= ccur(agvalTblData(14,apintIdx)) - ccur(agvalTblData(15,apintIdx))%>">
		<%next
		agintMenuCnt = apintIndex%>
		<input type="hidden" name="hidkbn" value="<%= agintkbn%>">
		<input type="hidden" name="hidBaikaG" value="<%=agvalMenuData(1,0)%>">
		<input type="hidden" name="hidArariG" value="<%=ccur(agvalMenuData(1,0)) - ccur(agvalMenuData(2,0))%>">
		<input type="hidden" name="hidSuryoG" value="<%=agvalMenuData(0,0)%>">
		<input type="hidden" name="Taisyo_Year" value="<%=request("Taisyo_Year")%>">
		<input type="hidden" name="Taisyo_Month" value="<%=request("Taisyo_Month")%>">
		<input type="hidden" name="Taisyo_Day" value="<%=request("Taisyo_Day")%>">
		<INPUT type="hidden" name="selKensu" value=<% = agintHyojiKensu %>>				<!--表示件数-->
		<input type="hidden" name="hidDate" value="<%=agstrDate%>">						<!--売上日-->
		<input type="hidden" name="hidTenpo" value="<%=agintTenpo%>">					<!--店舗コード-->
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">				<!--企業コード-->
		<input type="hidden" name="selMenu" value="<%=agintMenuCd%>">					<!--ﾒﾆｭｰ部門コード-->
		<input type="hidden" name="hidMenuCnt" value="<%=agintMenuCnt%>">				<!--ページ件数-->
		<input type="hidden" name="nextjyoken" value="<%=request("nextjyoken")%>">		<!--売上入力からの引継ぎ条件-->
		<INPUT type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">			<!--セッションID-->
		<INPUT TYPE="HIDDEN" NAME="hidSysDate" VALUE="<%=agstrSysDate%>" >				<!--作成日時-->
		<INPUT type="hidden" name="hidPhase">											<!--ﾌｪｲｽﾞ-->
		<INPUT type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
		<INPUT type="hidden" name="hidUpFlg"	 value=0>								<!--更新ﾌﾗｸﾞ-->
		<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>	<!--明細件数-->
		<INPUT type="hidden" name="hidBtnMode"	 value=<%=Request("hidBtnMode")%>>		<!--ﾎﾞﾀﾝﾓｰﾄﾞ  '-->
		<% 'ins-sta 2001/11/30 by にしむら %>
		<input type="hidden" name="hidHiSouriage" value="<%=agHiSouriage%>">
		<input type="hidden" name="hidHiJnuriage" value="<%=agHiJnuriage%>">
		<input type="hidden" name="hidHiKei" value="<%=agHiKei%>">
		<% 'ins-end 2001/11/30 %>
		<input type="hidden" name="hidNyuryokuFlg" value="0">
		
	</form>
	<script language="javascript">
	<!--
		//フェイズ
		document.frmMeisai.hidPhase.value=1;
		
		function MovePage(xNum)
		{
			frmMeisai.hidKensakuHoukou.value=1;
			frmMeisai.hidPhase.value=1;		
			frmMeisai.hidRcdNumber.value=<%=agintHyojiKensu%> * (xNum - 2);
			frmMeisai.submit();
		}
	-->
	</script>
	</body>
	
	</html>
<%	
	SetHTML = SQL_SUCCESS
end function

function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(12桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintNum
'Dim apintKekka
'Dim apintLen
	apintNum = Formatnumber(xNum,0,-1,0,-1)
'	select case len(apintNum)
'	case 1,2,3
'		apintKekka = apintNum
'	case 6,5,4
'		if clng(apintNum) < 0 and len(apintNum) = 4 then     '-対応
'			apintKekka = xNum   
'		else
'		apintLen = len(apintNum) - 3
'		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
'		end if		
'	case 7,8,9
'		if clng(apintNum) < 0 and len(apintNum) = 7 then		'-対応
'			apintKekka = left(apintNum,4) & "," & right(apintNum,3)
'		else
'		apintLen = len(apintNum) - 6
'		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
'		end if
'	case 10,11,12
'		if clng(apintNum) < 0 and len(apintNum) = 10 then		'-対応
'			apintLen = len(apintNum) - 6
'			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
'		else
'		apintLen = len(apintNum) - 9
'		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
'		end if
'	end select 
	cfKanmaformat = apintNum
end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
		case 2 
			apstrMsg = "企業マスタに必要なデータが存在しません"
		case 10 
			apstrMsg = "店舗マスタに必要なデータが存在しません"
		case 11
			apstrMsg = "メニュー部門マスタに必要なデータが存在しません"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	'HTML作成
	
	%>
	
	<body>
	<form action="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" name="frmError" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	<script language="javascript">
	<!--
		parent.fraCommand.location.href='command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	-->
	</script>	
	</html>
<%
end sub

sub asEndHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asEndHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2001/12/25 Ver 002 版数を002とする  by 宮城
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 2 
			apstrMsg = "入力データが存在しないため更新を行いませんでした。"
		case 3
			if agintONFlg = 0 then
				apstrMsg = "新規登録が正常に完了しました"
			else
				apstrMsg = "更新登録が正常に完了しました"
			end if
	end select
	'HTML作成
	
	%>	
	<body>
	<form action="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" name="frmCommit" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</form>
	<script language="javascript">
	<!--
		parent.fraCommand.location.href='command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	-->
	</script>	
	</html>
<%
end sub%>