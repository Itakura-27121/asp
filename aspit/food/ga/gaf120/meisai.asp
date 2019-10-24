<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名	　: meisai.asp
'*  機能概要　: 検索結果画面表示・更新処理
'*  備考	　:
'*  更新履歴　: 2001/09/20 Ver 001     版数を001とする  by 宮城
'*            : 2007/07/30 Rev 7.7.30  日別時間Fの分の判定を変更 by 安倍
'*            : 2009/10/05 Rev 9.10.5  入力制限処理追加、Enter押下で入力項目を移動 by 鈴木
'*            : 2009/10/26 Rev 9.10.26 入力可能時刻による制御を追加 by 鈴木
'*          　: Rev 15.8.26  内税消費税の減算を削除  by 樋野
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

function CommandRedraw(vDisableFlg)
{
	var xintPhase
	xintPhase = 1
	if (vDisableFlg != "") {
		xintPhase = 0
	}
	
	parent.fraCommand.location.href="command.asp?hidCommandPhase=" + xintPhase + "&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>";
}

//フォーカスセット
function afSet_Focus()
{
	parent.fraMeisai.frmMeisai.txtSkumi0.focus();
}

function afKoushin_Chk()
{
	if (afSkumi()==false){return false;}
	if (afOkumi()==false){return false;}
	if (afSkyakuTan()==false){return false;}	
	if (afOkyakuTan()==false){return false;}			
				
			
		
	
	
	//精算時間組数//オーダー時間組数//精算時間客単価合計//オーダー時間客単価合計
	//更新時入力項目チェック
	
	var n = frmMeisai.hidTimeCnt.value;
	var i = 0;
	var xObject;
	var xValue;
	var xObject2;
	
	while (i < n){
		
		xObject = parent.fraMeisai.frmMeisai.elements['txtSkumi' + i]
		
		if (xObject.value == '') {xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (csFuncIsBlank(xObject,"精算時間組数")  == false) {return false;break;}
		if (csFuncToHankaku(xObject)               == false) {return false;break;}
		if (csFuncIsNumeric2(xObject,6,0)          == false) {return false;break;}
		if (afPluschk(xObject)                     == false) {return false;break;}
		cfFormatNumber(xObject,6,0,1,false)
		
		xObject = document.frmMeisai.elements['txtSkyaku' + i]
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (csFuncIsBlank(xObject,"精算時間客数")  == false) {return false;break;}
		if (csFuncToHankaku(xObject)               == false) {return false;break;}
		if (csFuncIsNumeric2(xObject,6,0)          == false) {return false;break;}
		if (afPluschk(xObject)                     == false) {return false;break;}
		
		xObject2 = document.frmMeisai.elements['txtSkin' + i]
		if (xObject2.value == ''){xObject2.value = 0;}
		xObject2.value = cfChgStrToNum(xObject2.value)
		if (csFuncIsBlank(xObject2,"精算時間金額") == false) {return false;break;}
		if (csFuncToHankaku(xObject2)              == false) {return false;break;}
		if (csFuncIsNumeric2(xObject2,9,0)         == false) {return false;break;}
		if (afPluschk(xObject2)                    == false) {return false;break;}
		
		/*
		if (xObject.value == 0){}
		else{
			if (xObject2.value == 0){
				cfFormatNumber(xObject,6,0,1,false)
				cfFormatNumber(xObject2,9,0,1,false)
				alert("精算時間に入力ミスが存在します");
				
				return false;
				break;return false;
			}
		}
		if (xObject2.value == 0){}
		else{
			if (xObject.value == 0){
				cfFormatNumber(xObject,6,0,1,false)
				cfFormatNumber(xObject2,9,0,1,false)
				alert("精算時間に入力ミスが存在します");
				
				return false;
				break;return false;
			}
		}
		*/
		cfFormatNumber(xObject,6,0,1,false)
		cfFormatNumber(xObject2,9,0,1,false)
		
		xObject = document.frmMeisai.elements['txtOkumi' + i]
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (csFuncIsBlank(xObject,"オーダー時間組数")  == false) {return false;break;}
		if (csFuncToHankaku(xObject)                   == false) {return false;break;}
		if (csFuncIsNumeric2(xObject,6,0)              == false) {return false;break;}
		if (afPluschk(xObject)                         == false) {return false;break;}
		cfFormatNumber(xObject,6,0,1,false)
		
		xObject = document.frmMeisai.elements['txtOkyaku' + i]
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value) 
		if (csFuncIsBlank(xObject,"オーダー時間客数")  == false) {return false;break;}
		if (csFuncToHankaku(xObject)                   == false) {return false;break;}
		if (csFuncIsNumeric2(xObject,6,0)              == false) {return false;break;}
		if (afPluschk(xObject)                         == false) {return false;break;}
		
		xObject2 = document.frmMeisai.elements['txtOkin' + i]
		if (xObject2.value == ''){xObject2.value = 0;}
		xObject2.value = cfChgStrToNum(xObject2.value)
		if (csFuncIsBlank(xObject2,"オーダー時間金額") == false) {return false;break;}
		if (csFuncToHankaku(xObject2)                  == false) {return false;break;}
		if (csFuncIsNumeric2(xObject2,9,0)             == false) {return false;break;}
		if (afPluschk(xObject2)                        == false) {return false;break;}
		/*
		if (xObject.value == 0){}
		else{
			if (xObject2.value == 0){
				cfFormatNumber(xObject,6,0,1,false)
				cfFormatNumber(xObject2,9,0,1,false)
				alert("オーダー時間に入力ミスが存在します");
			
				return false;
				break;return false;
			}
		}
		if (xObject2.value == 0){}
		else{
			if (xObject.value == 0){
				cfFormatNumber(xObject,6,0,1,false)
				cfFormatNumber(xObject2,9,0,1,false)
				alert("オーダー時間に入力ミスが存在します");
			
				return false;
				break;return false;
			}
		}
		*/
		cfFormatNumber(xObject,6,0,1,false)
		cfFormatNumber(xObject2,9,0,1,false)
		i++
	}
	
	/*
	if (parent.fraMidashi.midSkumi.innerHTML != parent.fraMidashi.midOkumi.innerHTML) {
		alert("精算合計とオーダ合計が異なります。")
		return false;
	}
	if (parent.fraMidashi.midSkin.innerHTML != parent.fraMidashi.midOkin.innerHTML) {
		alert("精算合計とオーダ合計が異なります。")
		return false;
	}
	if (parent.fraMidashi.midSkyaku.innerHTML != parent.fraMidashi.midOkyaku.innerHTML) {
		alert("精算合計とオーダ合計が異なります。")
		return false;
	}
	*/
	return true
}

function afSkumi()
{
	var n = frmMeisai.hidTimeCnt.value;
	var i = 0;
	var xObject;
	var xGoukei = 0;
	var xValue;

	while (i < n){	
		xObject = document.frmMeisai.elements['txtSkumi' + i]
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (xObject.value>999999){alert("6桁以上の入力はできません");xObject.focus();return false;}
		if (csFuncIsBlank(xObject,"精算時間組数")==false){return false;}
		if (csFuncToHankaku(xObject)==false){return false;}
		if (csFuncIsNumeric2(xObject,6,0)==false){return false;}
		if (afPluschk(xObject)==false){return false;}
		
		xValue = xObject.value;
		xGoukei = eval(xGoukei) + eval(xValue);
		cfFormatNumber(xObject,6,0,1,false)
		i++
	}
	frmMidashi.hidSkumi.value = xGoukei;					//精算組数合計(隠し)
	xGoukei=afCanma(xGoukei);
	parent.fraMidashi.midSkumi.innerHTML = xGoukei;			//精算組数合計
	return true;
}
function afSkyaku(xLabel,xKyaku,xKin)
{
	var xObject = xKyaku;
	var xObject2 = xKin;
	var xKyaku;
	var xKingaku;
	var xGoukei;
	
	if (xKyaku.value == ''){xKyaku.value = 0;}
	xKyaku.value = cfChgStrToNum(xKyaku.value)
	if (xKyaku.value>999999){alert("6桁以上の入力はできません");xKyaku.focus();return false;}
	if (csFuncIsBlank(xKyaku,"精算時間客数")==false){return false;}
	if (csFuncToHankaku(xKyaku)==false){return false;}
	if (csFuncIsNumeric2(xKyaku,6,0)==false){return false;}
	if (afPluschk(xKyaku)==false){return false;}
	
	if (xKin.value == ''){xKin.value = 0;}
	xKin.value = cfChgStrToNum(xKin.value)
	if (xKin.value>999999999){alert("9桁以上の入力はできません");xKin.focus();return false;}
	if (csFuncIsBlank(xKin,"精算時間金額")==false){return false;}
	if (csFuncToHankaku(xKin)==false){return false;}
	if (csFuncIsNumeric2(xKin,9,0)==false){return false;}
	if (afPluschk(xKin)==false){return false;}
	
	xKyaku = xKyaku.value;
	xKingaku = xKin.value;
	
	xGoukei = xKingaku / xKyaku;				//精算客単価
	xGoukei = Math.round(Number(xGoukei))		//四捨五入
	xGoukei=afCanma(xGoukei)							//カンマ編集
	if (xKyaku==0||xKingaku==0){xGoukei=0}
	xLabel.innerHTML = "";
	xLabel.innerHTML = xGoukei;					//精算客単価
	
	
	cfFormatNumber(xObject,6,0,1,false)
	cfFormatNumber(xObject2,9,0,1,false)
	return true;
			//精算金額・組数集計
}
function afSkyakuTan()
{
	var n = frmMeisai.hidTimeCnt.value;
	var i = 0;
	var xObject;
	var xKyaku = 0;
	var xValue;
	var xValue2;
	var xKingaku = 0;
	var xObject2;
	var xTankaKei;
	var kyaku;
	var kingaku;
	
	while (i < n){	
		
		
		xObject = document.frmMeisai.elements['txtSkyaku' + i]
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (csFuncIsBlank(xObject,"精算時間客数")==false){return false;break;}
		if (csFuncToHankaku(xObject)==false){return false;break;}
		if (csFuncIsNumeric2(xObject,6,0)==false){return false;break;}
		if (afPluschk(xObject)==false){return false;break;}
		
		
		xObject2 = document.frmMeisai.elements['txtSkin' + i]
		if (xObject.value == ''){xObject2.value = 0;}
		xObject2.value = cfChgStrToNum(xObject2.value)
		if (csFuncIsBlank(xObject2,"精算時間金額")==false){return false;break;}
		if (csFuncToHankaku(xObject2)==false){return false;break;}
		if (csFuncIsNumeric2(xObject2,9,0)==false){return false;break;}
		if (afPluschk(xObject2)==false){return false;break;}
		
		xValue = xObject.value;
		xKyaku = eval(xKyaku) + eval(xValue);		//見出し客数
		xValue2 = xObject2.value;
		xKingaku = eval(xKingaku) + eval(xValue2);	//見出し金額
		
		cfFormatNumber(xObject,6,0,1,false)
		cfFormatNumber(xObject2,9,0,1,false)
		i++
	}
	frmMidashi.hidSkyaku.value = xKyaku;					//精算客数合計(隠し)
	frmMidashi.hidSkin.value = xKingaku;					//精算金額合計(隠し)
	
	kyaku=afCanma(xKyaku);
	kingaku=afCanma(xKingaku);
	parent.fraMidashi.midSkyaku.innerHTML = kyaku;		//精算客数合計
	parent.fraMidashi.midSkin.innerHTML = kingaku;		//精算金額合計
	
	xTankaKei = xKingaku / xKyaku;					//精算客単価計
	xTankaKei = Math.round(Number(xTankaKei))		//四捨五入
	xTankaKei=afCanma(xTankaKei)								//カンマ編集
	if (xKyaku==0||xKingaku==0){xTankaKei=0}
	parent.fraMidashi.midStan.innerHTML = "";
	parent.fraMidashi.midStan.innerHTML = xTankaKei;
	return true;
}
function afOkumi()
{
	var n = frmMeisai.hidTimeCnt.value;
	var i = 0;
	var xObject;
	var xGoukei = 0;
	var xValue;
	while (i < n){	
		xObject = document.frmMeisai.elements['txtOkumi' + i]
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (xObject.value>999999){alert("6桁以上の入力はできません");xObject.focus();return false;}
		if (csFuncIsBlank(xObject,"オーダー時間組数")==false){return false;}
		if (csFuncToHankaku(xObject)==false){return false;}
		if (csFuncIsNumeric2(xObject,6,0)==false){return false;}
		if (afPluschk(xObject)==false){return false;}
		xValue = xObject.value;
		xGoukei = eval(xGoukei) + eval(xValue);
		cfFormatNumber(xObject,6,0,1,false)
		i++
	}
	frmMidashi.hidOkumi.value = xGoukei;				//オーダー組数合計(隠し)
	xGoukei=afCanma(xGoukei);
	parent.fraMidashi.midOkumi.innerHTML = xGoukei;	//オーダー組数合計
	return true;
	
}
function afOkyaku(xLabel,xKyaku,xKin)
{
	var xObject = xKyaku;
	var xObject2 = xKin;
	var xKyaku;
	var xKingaku;
	var xGoukei = 0;
	
	if (xKyaku.value == ''){xKyaku.value = 0;}
	xKyaku.value = cfChgStrToNum(xKyaku.value)
	if (xKyaku.value>999999){alert("6桁以上の入力はできません");xKyaku.focus();return false;}
	if (csFuncIsBlank(xKyaku,"オーダー時間客数")==false){return false;}
	if (csFuncToHankaku(xKyaku)==false){return false;}
	if (csFuncIsNumeric2(xKyaku,6,0)==false){return false;}
	if (afPluschk(xKyaku)==false){return false;}
	
	if (xKin.value == ''){xKin.value = 0;}
	xKin.value = cfChgStrToNum(xKin.value)
	if (xKin.value>999999999){alert("9桁以上の入力はできません");xKin.focus();return false;}
	if (csFuncIsBlank(xKin,"オーダー時間金額")==false){return false;}
	if (csFuncToHankaku(xKin)==false){return false;}
	if (csFuncIsNumeric2(xKin,9,0)==false){return false;}
	if (afPluschk(xKin)==false){return false;}
	
	xKyaku = xKyaku.value;
	xKingaku = xKin.value;
	
	xGoukei = xKingaku / xKyaku;				//オーダー客単価
	xGoukei = Math.round(Number(xGoukei))		//四捨五入
	xGoukei=afCanma(xGoukei)							//カンマ編集
	if (xKyaku==0||xKingaku==0){xGoukei=0}
	xLabel.innerHTML = "";
	xLabel.innerHTML = xGoukei;					//オーダー客単価
	
	cfFormatNumber(xObject,6,0,1,false)
	cfFormatNumber(xObject2,9,0,1,false)
	return true;
		//オーダー金額・組数集計
}
function afOkyakuTan()
{
	var n = frmMeisai.hidTimeCnt.value;
	var i = 0;
	var xObject;
	var xObject2;
	var xValue;
	var xValue2;
	var xKingaku = 0;
	var xKyaku = 0;
	var xTankaKei;
	var kyaku;
	var kingaku;
	
	while (i < n){	
		xObject = document.frmMeisai.elements['txtOkyaku' + i]
		if (xObject.value == ''){xObject.value = 0;}
		xObject.value = cfChgStrToNum(xObject.value)
		if (xObject.value>999999){alert("6桁以上の入力はできません");xObject.focus();return false;}
		if (csFuncIsBlank(xObject,"オーダー時間客数")==false){return false;break;}
		if (csFuncToHankaku(xObject)==false){return false;break;}
		if (csFuncIsNumeric2(xObject,6,0)==false){return false;break;}
		if (afPluschk(xObject)==false){return false;break;}
		
		xObject2 = document.frmMeisai.elements['txtOkin' + i]
		if (xObject.value == ''){xObject2.value = 0;}
		xObject2.value = cfChgStrToNum(xObject2.value)
		if (xObject2.value>999999999){alert("9桁以上の入力はできません");xObject2.focus();return false;}
		if (csFuncIsBlank(xObject2,"オーダー時間金額")==false){return false;break;}
		if (csFuncToHankaku(xObject2)==false){return false;break;}
		if (csFuncIsNumeric2(xObject2,9,0)==false){return false;break;}
		if (afPluschk(xObject2)==false){return false;break;}
		
		xValue = xObject.value;
		xKyaku = eval(xKyaku) + eval(xValue);		//見出し客数
		xValue2 = xObject2.value;
		xKingaku = eval(xKingaku) + eval(xValue2);	//見出し金額
		
		cfFormatNumber(xObject,6,0,1,false);
		cfFormatNumber(xObject2,9,0,1,false);
		i++
	}
	
	frmMidashi.hidOkyaku.value = xKyaku;					//オーダー客数合計(隠し)
	frmMidashi.hidOkin.value = xKingaku;					//オーダー金額合計(隠し)
	kyaku=afCanma(xKyaku);
	kingaku=afCanma(xKingaku);
	parent.fraMidashi.midOkyaku.innerHTML = kyaku;		//オーダー客数合計
	parent.fraMidashi.midOkin.innerHTML = kingaku;		//オーダー金額合計
	
	xTankaKei = xKingaku / xKyaku;					//オーダー客単価計
	xTankaKei = Math.round(Number(xTankaKei))		//四捨五入
	xTankaKei=afCanma(xTankaKei);								//カンマ編集
	if (xKyaku==0||xKingaku==0){xTankaKei=0}
	parent.fraMidashi.midOtan.innerHTML = "";
	parent.fraMidashi.midOtan.innerHTML = xTankaKei;
	return true;
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
function afPluschk(xObject)
{
	//マイナス入力チェック
	//メッセージ表示・セットフォーカス
	var xVal = xObject.value;
	if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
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
Dim apintError
Dim aglngKigyoCd				'所属企業コード
Dim agintkbn 					'本部or店舗
Dim agstrDate					'対象日
Dim agstrDateF					'対象日FROM
Dim agstrSessionID
Dim agstrSysDate
Dim agintTenpo				    '店舗ﾃﾞｰﾀ
Dim agstrSql

Dim agintNendoFlg
Dim agintGetudoFlg
Dim agstrKessanM
Dim agstrKessanD
Dim agstrDateN_F
Dim agstrDateN_T

Dim apintKSFlg					'新規or更新判断
Dim apintMFlg					'メッセージ
Dim agintTenpoCD
Dim agintTimeCnt

Dim agvalTblData()				'検索結果データ配列
Dim apvalTblCnt					'検索結果データ
Dim agvalTimeData()				'検索結果データ配列
Dim apvalTimeCnt					'検索結果データ
Dim agvalTicData()				'検索結果データ
Dim apvalTicCnt					'検索結果データ配列
Dim apintTimeCnt

Dim agintMsg
Dim apstart
	
Dim YosanKyaku
Dim JissekiKyaku
Dim YosanKin
Dim JissekiKin
Dim Hiritu
Dim agintHasu
Dim agintHasuCnt

Dim aglngkoushin()
'---ins-sta 2001/11/29 by にしむら
dim agHiSouriage				'A_日別売上F(総売上)
dim agHiJnuriage				'A_日別売上F(純売上)
dim agHiKei						'A_日別売上F(合計)
dim agHiKumisu					'A_日別売上F(組数)
dim agHiKyakusu					'A_日別売上F(客数)
'---ins-end 2001/11/29

'*********************************** add-start Rev 9.10.5 By 鈴木 入力制御処理を追加
Dim apblnIsInputable	'入力可能ﾌﾗｸﾞ
'*********************************** add-end   Rev 9.10.5 By 鈴木

call cfFormatNumber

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
	Dim apintIdx
	dim apintFhase
	
	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	apintFhase = request("hidPhase")
	if apintFhase = 0 then				'----検索ボタン押下時----
	
		for apintIdx = 0 to 2
			select case apintIdx
			case 0
				'引継データの格納
				 apintError = Getdate
			case 1
				'ファイルの検索
				 apintError =  Kensaku
			case 2
				'HTML本文
				apintError =  SetHTML
			end select
			
			If apintError <> SQL_SUCCESS then			
				Call asErrorHTML(apintError)
				Exit Sub
			End If	
		
		next
	
	else								'----更新ボタン押下時----
		for apintidx = 0 to 2
			select case apintidx
			case 0
				call asGetKoushinData				'データ取得
			case 1
				apinterror = SearchDate				'データ検索
			case 2
				if not(cfConnectDatabase) then		'データベース接続
					call asDisplayMsg(99)		'接続エラー
					exit sub
				end if
	
				objConn.BeginTrans					'ﾄﾗﾝｻﾞｸｼｮﾝ
				
				if apintKSFlg = 1 then				'既存データの削除
					apinterror = afShinki
					apintMFlg = 1
				else
					apintMFlg = 0
				end if 					
				apinterror = afKoushin				 'データ登録
			end select
			if apintError <> SQL_SUCCESS then
				if apintidx = 2 then
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					call cfCloseDatabase		'接続解除
				end if
				call asErrorHTML(apintError)
				Exit Sub
			end if	
		next
		objConn.CommitTrans							'ｺﾐｯﾄ
		call cfCloseDatabase						'接続解除
		call asEndHTML(apintMFlg)
	end if
	
end sub

function afShinki
'************************************************************************
'*  関数名　　: function afShinki() 
'*  版数　　　: 001
'*  機能概要　: 既存データの削除
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
	agstrsql = "delete from A_日別時間売上F where 企業CD = " & aglngkigyocd & " AND " _
			 & "店舗CD = " & agintTenpo & " AND 売上日 = '"& agstrDate & "'"
	select case cfExecSql(agstrsql)
	case false
		'エラー
		afShinki = SQL_NG
		exit function
	case true 
		afShinki  = SQL_SUCCESS
	end select
end function

function afKoushin
'************************************************************************
'*  関数名　　: function afKoushin() 
'*  版数　　　: 001
'*  機能概要　: 更新登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintidx
	Dim apintFlg
	apintFlg = 0
	afKoushin  = SQL_SUCCESS
	for apintidx = 0 to agintTimeCnt - 1
		if aglngkoushin(apintidx,1) <> 0 or aglngkoushin(apintidx,2) <> 0 or _
		   aglngkoushin(apintidx,3) <> 0 or aglngkoushin(apintidx,4) <> 0 or _
		   aglngkoushin(apintidx,5) <> 0 or aglngkoushin(apintidx,6) <> 0 then	'データの有無Chk
			agstrSQL = "insert into A_日別時間売上F (企業CD,店舗CD,売上日,時間,分,O組数,O客数,O金額,S組数,S客数," _
					 & "S金額,ﾕｰｻﾞID,更新日付) VALUES (" & aglngKigyoCd & "," & agintTenpo & ",'" & agstrDate & "'," _
					 & "" & cint(left(aglngkoushin(apintidx,0),2))& "," & cint(right(aglngkoushin(apintidx,0),2))& "," _
					 & "" & aglngkoushin(apintidx,4) & "," & aglngkoushin(apintidx,5) & "," & aglngkoushin(apintidx,6) & "," _
					 & "" & aglngkoushin(apintidx,1) & "," & aglngkoushin(apintidx,2) & "," & aglngkoushin(apintidx,3) & "," _
					 & "'" & agstrSessionID & "','" & agstrSysDate & "')"
	
			select case cfExecSql(agstrSQL)
			case false
				'エラー
				afKoushin = SQL_NG
				exit for
			case true 
				afKoushin  = SQL_SUCCESS
			end select
			apintFlg = 1
		end if
	next
	if apintFlg = 0 then apintMFlg = 2
	
end function

sub asGetKoushinData
'************************************************************************
'*  関数名　　: sub asGetKoushinData() 
'*  版数　　　: 001
'*  機能概要　: データ取得((更新時))
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintidx
	Dim apintTimeCnt
	
	agstrSysDate = cfSetdatetime()				'更新日付
	agstrSessionID = Session("LogonID")			'セッションID
	aglngKigyoCd = request("hidKigyo")		'企業CD
	agintTenpo = request("hidTenpo")			'店舗CD
	agstrDate = request("hidDate")				'対象日付
	agintTimeCnt = request("hidTimeCnt")	'時間帯数取得
	redim preserve aglngkoushin(agintTimeCnt - 1,6)
	
	for apintidx = 0 to agintTimeCnt - 1
		aglngkoushin(apintidx,0) = request("hidtime" & apintidx & "")				'時間帯
		aglngkoushin(apintidx,1) = clng(request("txtSkumi" & apintidx & ""))		'精算時間組数
		aglngkoushin(apintidx,2) = clng(request("txtSkyaku" & apintidx & ""))		'精算時間客数
		aglngkoushin(apintidx,3) = clng(request("txtSkin" & apintidx & ""))	'精算時間金額
		aglngkoushin(apintidx,4) = clng(request("txtOkumi" & apintidx & ""))		'オーダー時間組数
		aglngkoushin(apintidx,5) = clng(request("txtOkyaku" & apintidx & ""))		'オーダー時間客数
		aglngkoushin(apintidx,6) = clng(request("txtOkin" & apintidx & ""))	'オーダー時間金額
	next	
end sub

function SearchDate
'************************************************************************
'*  関数名　　: function SearchDate() 
'*  版数　　　: 001
'*  機能概要　: データの検索(更新時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/25 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintSerCnt
	Dim apintSerData()
	
	agstrsql = "select 企業CD from A_日別時間売上F where 企業CD = " & aglngKigyoCd & " AND " _
	         & "店舗CD = " & agintTenpo & " AND 売上日 = '" & agstrDate & "'"
	select case cfMkArraySearchData(agstrSql,apintSerCnt,apintSerData,True)	'検索データの取得
	case SQL_NG
		SearchDate = SQL_NG
		exit function
	case SQL_DATA_NONE		'新規登録時
		apintKSFlg = 0
	case SQL_SUCCESS	'更新登録時
		apintKSFlg = 1
	end select
	SearchDate = SQL_SUCCESS
end function

Function Getdate
'************************************************************************
'*  関数名　　: function Getdate() 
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

	aglngKigyoCd = Request("hidKigyoCd")
	agintkbn = request("hidkbn")
	if agintkbn = 1 then  '本部
		agintTenpo = request("selTenpo")
	else				  '店舗
		agintTenpo = request("hidTenpoData")
	end if
	
	'売上日
	apstrDateY = request("Taisyo_Year")
	apstrDateM = request("Taisyo_Month")
	apstrDateD = request("Taisyo_Day")
	agstrDate = apstrDateY & "/" & apstrDateM & "/" & apstrDateD
	
	agstrKessanM = request("hidkessanM")
	agstrKessanD = request("hidKessanD")
	agintNendoFlg = request("hidNendoFlg")
	agintGetudoFlg = request("hidGetudoFlg")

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
				Getdate = SQL_NG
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
	
	Getdate  = SQL_SUCCESS
end function

function Kensaku
'************************************************************************
'*  関数名　　: function Kensaku() 
'*  版数　　　: 001
'*  機能概要　: 検索＆格納処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintIdx
	Dim apintIdx2
	Dim apintindex
	Dim apintTime
	Dim apstrTime
	Dim apvalTbletc()
	apintTime = 0
	Redim preserve agvalTimeData(9,47)			'時刻セット
	for apintIdx = 0 to 47
	
		agvalTimeData(0,apintIdx) = 0			'格納有り：１、格納無し：０
		
		apintTime = right("0000"&apintTime,4)
		
		agvalTimeData(1,apintIdx) = apintTime
		
		if right(apintTime,2) = "30" then
			apintTime = apintTime + 70
		else
			apintTime = apintTime + 30
		end if
		
	next
	
	
	call asMakebaseSQL()	'SQL文作成(M_売上基本)
	
	
	select case cfMkArraySearchData(agstrSql,apvalTicCnt,agvalTicData,True)	'検索データの取得
	case SQL_NG	'エラー
		Call csOutputLogTxt(Err.number, "Kensaku(meisai.asp):" & Err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		Kensaku = SQL_NG
		exit function
	case SQL_DATA_NONE	'検索データ無し
		Kensaku = 3
		exit function
	end select
	
	for	apintIdx = 5 to 52 
		if 	agvalTicData(apintIdx,0) <> "0" then		'時間帯にﾌﾗｸﾞを立てる。
			apintIdx2 = apintIdx - 5
			agvalTimeData(0,apintIdx2) = agvalTicData(apintIdx,0)
			agvalTimeData(2,apintIdx2) = 0
			agvalTimeData(3,apintIdx2) = 0
			agvalTimeData(4,apintIdx2) = 0
			agvalTimeData(5,apintIdx2) = 0
			agvalTimeData(6,apintIdx2) = 0
			agvalTimeData(7,apintIdx2) = 0
			agvalTimeData(8,apintIdx2) = 0
			agvalTimeData(9,apintIdx2) = 0
		end if
	next
	'データの並べ替え
	redim preserve apvalTbletc(9,47)
	for apintidx = 1 to 48
		for apintindex = 0 to ubound(agvalTimeData,2)
			if apintidx = clng(agvalTimeData(0,apintindex)) then  	    		'それぞれの格納場所
				apvalTbletc(0,apintidx-1) = agvalTimeData(0,apintindex)		'時間順
				apvalTbletc(1,apintidx-1) = agvalTimeData(1,apintindex)		'時間(hhmm)
				apvalTbletc(2,apintidx-1) = agvalTimeData(2,apintindex)		'S組数
				apvalTbletc(3,apintidx-1) = agvalTimeData(3,apintindex)		'S客数
				apvalTbletc(4,apintidx-1) = agvalTimeData(4,apintindex)		'S金額
				apvalTbletc(5,apintidx-1) = agvalTimeData(5,apintindex)		'S客単価
				apvalTbletc(6,apintidx-1) = agvalTimeData(6,apintindex)		'O組数
				apvalTbletc(7,apintidx-1) = agvalTimeData(7,apintindex)		'O客数
				apvalTbletc(8,apintidx-1) = agvalTimeData(8,apintindex)		'O金額
				apvalTbletc(9,apintidx-1) = agvalTimeData(9,apintindex)		'O客単価
			end if
		next
	next
	for apintindex = 0 to 47
		for apintidx = 0 to 9
			agvalTimeData(apintidx,apintindex) = apvalTbletc(apintidx,apintindex)
		next
	next
	
	call asMakeSQL()	'SQL文作成(A_日別時間F)
	
	
	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,True)	'検索データの取得
	case SQL_NG			'エラー
		Call csOutputLogTxt(Err.number, "Kensaku(meisai.asp):" & Err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		Kensaku = SQL_NG
		exit function
	case SQL_SUCCESS
	for apintidx = 0 to ubound(agvalTblData,2)
		for apintIdx2 = 0 to 47
			if agvalTimeData(1,apintIdx2) = right("00"& agvalTblData(0,apintIdx),2) & right("00"& agvalTblData(1,apintIdx),2) then
				agvalTimeData(0,apintIdx2) = 2								'確認ﾌﾗｸﾞ
				agvalTimeData(2,apintIdx2) = agvalTblData(2,apintIdx)		'S組数
				agvalTimeData(3,apintIdx2) = agvalTblData(3,apintIdx)		'S客数
				agvalTimeData(4,apintIdx2) = agvalTblData(4,apintIdx)		'S金額
				if agvalTimeData(3,apintIdx2) <> "0" and agvalTimeData(4,apintIdx2) <> "0" then
					agvalTimeData(5,apintIdx2) = Round(clng(agvalTimeData(4,apintIdx2)) / clng(agvalTimeData(3,apintIdx2)))
				else
					agvalTimeData(5,apintIdx2) = agvalTblData(5,apintIdx)		'S客単価
				end if
				agvalTimeData(6,apintIdx2) = agvalTblData(6,apintIdx)		'O組数
				agvalTimeData(7,apintIdx2) = agvalTblData(7,apintIdx)		'O客数
				agvalTimeData(8,apintIdx2) = agvalTblData(8,apintIdx)		'O金額
				if agvalTimeData(7,apintIdx2) <> "0" and agvalTimeData(8,apintIdx2) <> "0" then
					agvalTimeData(9,apintIdx2) = Round(clng(agvalTimeData(8,apintIdx2)) / clng(agvalTimeData(7,apintIdx2)))

				else
					agvalTimeData(9,apintIdx2) = agvalTblData(9,apintIdx)		'O客単価	
				end if
			end if
		next
	next
	end select	
	
	'---ins-sta 2001/11/29 by にしむら
	'見出しに日報情報を表示
	call asMakeHedSQL()									'SQL文作成(A_日別売上F)

	select case cfMkArraySearchData(agstrSql,apvalTblCnt,agvalTblData,True)		'検索データの取得
	case SQL_NG			'エラー
		Call csOutputLogTxt(Err.number, "Kensaku(meisai.asp):" & Err.Description & "【SQL】" & agstrSql, "Error",Session("PROCID"))
		Kensaku = SQL_NG
		exit function
	case SQL_SUCCESS
		agHiSouriage = agvalTblData(0,0)				'A_日別売上F(総売上)
		agHiJnuriage = agvalTblData(1,0)				'A_日別売上F(純売上)
		agHiKei		 = agvalTblData(2,0)				'A_日別売上F(合計)
		agHiKumisu	 = agvalTblData(3,0)				'A_日別売上F(組数)
		agHiKyakusu  = agvalTblData(4,0)				'A_日別売上F(客数)
	case else
		agHiSouriage = 0
		agHiJnuriage = 0
		agHiKei	     = 0
		agHiKumisu	 = 0				
		agHiKyakusu  = 0					
	end select	
	'---ins-end 2001/11/29 
	
	Kensaku = SQL_SUCCESS
	
end function

sub asMakeHedSQL
'************************************************************************
'*  関数名　　: Sub asMakeHedSQL() 
'*  機能概要　: SQL文作成処理(A_日別売上F)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/29 Ver 001 版数を001とする  by にしむら
'*          　: Rev 15.8.26  内税消費税の減算を削除  by といの
'************************************************************************
	agstrSql = "SELECT 総売上,純売上,純売上 + 消費税 AS 合計,組数,客数" _
			 & " FROM A_日別売上F" _ 
			 & " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD =" & agintTenpo _
			 & " AND 売上日='" & agstrDate & "';"
end sub

sub asMakeSQL
'************************************************************************
'*  関数名　　: Sub asMakeSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理(A_日別時間F)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'************************************************************************
	agstrSql = "SELECT 時間, case when 分 < 30 then 0 else 30 end as 分," _
			 & "S組数,S客数,S金額," & 0 & ",O組数,O客数,O金額," & 0 & " " _
			 & "FROM A_日別時間売上F " _
			 & "GROUP BY 時間,分," _
			 & "S組数,S客数,S金額,O組数,O客数,O金額,企業CD,店舗CD,売上日 " _
			 & "Having 企業CD=" & aglngKigyoCd & " AND 店舗CD =" & agintTenpo & " " _
			 & "AND 売上日='" & agstrDate & "';"
end sub

sub asMakebaseSQL
'************************************************************************
'*  関数名　　: Sub asMakebaseSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文作成処理(売上基本)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/20 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2004/07/28 Ver 002 業態別基本マスタ対応  by 山村
'************************************************************************
Dim xIdx

	agstrSql = " SELECT M_売上基本.企業CD,M_売上基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_B"
	agstrSql = agstrSql & ",IsNull(M_売上業態基本.出力時間区分,M_売上基本.出力時間区分)"
	agstrSql = agstrSql & ",IsNull(M_売上業態基本.分析時間単位,M_売上基本.分析時間単位)"
	for xIdx=0 to 47
		agstrSql = agstrSql & ",IsNull(M_売上業態基本.出力順" & xIdx & ",M_売上基本.出力順" & xIdx & ")"
	next
	agstrSql = agstrSql & " FROM M_売上基本 LEFT JOIN"
	agstrSql = agstrSql & " (SELECT M_売上業態基本.* FROM M_店舗 INNER JOIN M_売上業態基本"
	agstrSql = agstrSql & "  ON M_店舗.企業CD=M_売上業態基本.企業CD AND M_店舗.業態CD=M_売上業態基本.業態CD"
	agstrSql = agstrSql & "  WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND 店舗CD=" & agintTenpo & ") M_売上業態基本 " 
	agstrSql = agstrSql & " ON M_売上基本.企業CD=M_売上業態基本.企業CD"
	agstrSql = agstrSql & " WHERE M_売上基本.企業CD=" & aglngKigyoCd

'	agstrSql = "SELECT * FROM M_売上基本 " _
'			 & "WHERE 企業CD=" & aglngKigyoCd 
end sub

Function SetHTML
'************************************************************************
'*  関数名　　: function SetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(検索結果)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*          　: 2009/10/05 Ver 002 入力制御処理を追加、Enter押下でフォーカス移動 by 鈴木
'************************************************************************
	Dim apintIdx
	Dim dateF
	Dim apintCnt
	
	'初期化
	apintCnt = 0
	
	'HTML作製
%>
<BODY onload="CommandRedraw('<%If Not apblnIsInputable Then Response.Write("0") End If%>');
              <%If apblnIsInputable Then%>afSet_Focus();<%End If%>">
<FORM name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp?hidPhase=1&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>">
	<TABLE ALIGN="center"  VALIGN="top" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<%For apintidx = 0 To 47%> 
	<%If CLng(agvalTimeData(0,apintIdx)) <> 0 Then%>		
	<TR>
		<%'時間%>
		<TD width="53px" height="10px"  align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<FONT color="white"><%=left(agvalTimeData(1,apintIdx),2) & "：" & right(agvalTimeData(1,apintIdx),2)%></FONT>
			<INPUT type="hidden" name="hidTime<%=apintCnt%>" value="<%=agvalTimeData(1,apintIdx)%>">
		</TD>
		<%'積算時間 - 組数(txtSkumi*)%>
		<TD width="75px" height="20px"bgcolor="<% = SELL_TABLE_FIELD %>" style="text-align:right" nowrap>
			<%If apblnIsInputable Then%>
			<INPUT type=text maxlength=7 style="width:75px;height:20px;text-align:right" name="txtSkumi<%=apintCnt%>" value="<%=agvalTimeData(2,apintIdx)%>"
			       onchange="afSkumi();"
			       onKeyDown="if(event.keyCode==13){event.keyCode=9};"></INPUT>
			<%Else%>
			<INPUT type="hidden" name="txtSkumi<%=apintCnt%>" value="<%=agvalTimeData(2,apintIdx)%>">
			<%= cfKanmaformat(agvalTimeData(2,apintIdx))%>
			<%End If%>
		</TD>
		<%'積算時間 - 客数(txtSkyaku*)%>
		<TD width="75px" height="20px"bgcolor="<% = SELL_TABLE_FIELD %>" style="text-align:right" nowrap>
			<%If apblnIsInputable Then%>
			<INPUT type=text maxlength=7 style="width:75px;height:20px;text-align:right" name="txtSkyaku<%=apintCnt%>" value="<%=agvalTimeData(3,apintIdx)%>"
			       onchange="if (afSkyaku(txtStan<%=apintCnt%>,document.frmMeisai.txtSkyaku<%=apintCnt%>,document.frmMeisai.txtSkin<%=apintCnt%>)){afSkyakuTan();}" 
			       onKeyDown="if(event.keyCode==13){event.keyCode=9};"></INPUT>
			<%Else%>
			<INPUT type="hidden" name="txtSkyaku<%=apintCnt%>" value="<%=agvalTimeData(3,apintIdx)%>">
			<%= cfKanmaformat(agvalTimeData(3,apintIdx))%>
			<%End If%>
		</TD>
		<%'積算時間 - 金額(txtSkin*)%>
		<TD width="85px" height="20px"bgcolor="<% = SELL_TABLE_FIELD %>" style="text-align:right" nowrap>
			<%If apblnIsInputable Then%>
			<INPUT type=text maxlength=11 style="width:85px;height:20px;text-align:right" name="txtSkin<%=apintCnt%>" value="<%=agvalTimeData(4,apintIdx)%>"
			       onchange="if (afSkyaku(txtStan<%=apintCnt%>,document.frmMeisai.txtSkyaku<%=apintCnt%>,document.frmMeisai.txtSkin<%=apintCnt%>)){afSkyakuTan();}" 
			       onKeyDown="if(event.keyCode==13){if(frmMeisai.txtSkumi<%=apintCnt+1%>!=undefined){txtSkumi<%=apintCnt+1%>.focus();txtSkumi<%=apintCnt+1%>.select();}else{txtOkumi0.focus();txtOkumi0.select();}};"></INPUT>
			<%Else%>
			<INPUT type="hidden" name="txtSkin<%=apintCnt%>" value="<%=agvalTimeData(4,apintIdx)%>">
			<%= cfKanmaformat(agvalTimeData(4,apintIdx))%>
			<%End If%>
		</TD>
		<%'積算時間 - 単価(txtStan*)%>
		<TD width="85px" height="20px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<LABEL style="width:85px;height:10px;text-align:middle" align="right" id="txtStan<%=apintCnt%>" ><%=cfKanmaformat(agvalTimeData(5,apintIdx))%></LABEL>
		</TD>
		<%'オーダー時間 - 組数(txtOkumi*)%>
		<TD width="75px" height="20px"bgcolor="<% = SELL_TABLE_FIELD %>" style="text-align:right" nowrap>
			<%If apblnIsInputable Then%>
			<INPUT type=text maxlength=7 style="width:75px;height:20px;text-align:right" name="txtOkumi<%=apintCnt%>" value="<%=agvalTimeData(6,apintIdx)%>"
			       onchange="afOkumi();"
			       onKeyDown="if(event.keyCode==13){event.keyCode=9};"></INPUT>
			<%Else%>
			<INPUT type="hidden" name="txtOkumi<%=apintCnt%>" value="<%=agvalTimeData(6,apintIdx)%>">
			<%= cfKanmaformat(agvalTimeData(6,apintIdx))%>
			<%End If%>
		</TD>
		<%'オーダー時間 - 客数(txtOkyaku*)%>
		<TD width="75px" height="20px"bgcolor="<% = SELL_TABLE_FIELD %>" style="text-align:right" nowrap>
			<%If apblnIsInputable Then%>
			<INPUT type=text maxlength=7 style="width:75px;height:20px;text-align:right" name="txtOkyaku<%=apintCnt%>" value="<%=agvalTimeData(7,apintIdx)%>"
			       onchange="if (afOkyaku(txtOtan<%=apintCnt%>,document.frmMeisai.txtOkyaku<%=apintCnt%>,document.frmMeisai.txtOkin<%= apintCnt%>)){afOkyakuTan();}"
			       onKeyDown="if(event.keyCode==13){event.keyCode=9};"></INPUT>
			<%Else%>
			<INPUT type="hidden" name="txtOkyaku<%=apintCnt%>" value="<%=agvalTimeData(7,apintIdx)%>">
			<%= cfKanmaformat(agvalTimeData(7,apintIdx))%>
			<%End If%>
		</TD>
		<%'オーダー時間 - 金額(txtOkin*)%>
		<TD width="85px" height="20px"bgcolor="<% = SELL_TABLE_FIELD %>" style="text-align:right" nowrap>
			<%If apblnIsInputable Then%>
			<INPUT type=text maxlength=11 style="width:85px;height:20px;text-align:right" name="txtOkin<%=apintCnt%>" value="<%=agvalTimeData(8,apintIdx)%>"
			       onchange="if (afOkyaku(txtOtan<%=apintCnt%>,document.frmMeisai.txtOkyaku<%=apintCnt%>,document.frmMeisai.txtOkin<%= apintCnt%>)){afOkyakuTan();}" 
			       onKeyDown="if(event.keyCode==13){if(frmMeisai.txtOkumi<%=apintCnt+1%>!=undefined){txtOkumi<%=apintCnt+1%>.focus();txtOkumi<%=apintCnt+1%>.select();}};"></INPUT>
			<%Else%>
			<INPUT type="hidden" name="txtOkin<%=apintCnt%>" value="<%=agvalTimeData(8,apintIdx)%>">
			<%= cfKanmaformat(agvalTimeData(8,apintIdx))%>
			<%End If%>
		</TD>
		<%'オーダー時間 - 単価(txtOtan*)%>
		<TD width="85px" height="20px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
			<LABEL style="width:85px;height:10px;text-align:middle" align="right"  id="txtOtan<%=apintCnt%>" ><%=cfKanmaformat(agvalTimeData(9,apintIdx))%></LABEL>
		</TD>
	</TR>
	<%apintCnt = apintCnt + 1%>
	<%End If%>
	<%Next%>

	</TABLE>
	<INPUT type="hidden" name="hidDate"      value="<%= agstrDate%>">
	<INPUT type="hidden" name="hidTenpo"     value="<%= agintTenpo%>">
	<INPUT type="hidden" name="hidKigyo"     value="<%= aglngKigyoCd%>">
	<INPUT type="hidden" name="hidKessanD"   value="<%= agstrKessanD%>">
	<INPUT type="hidden" name="hidKessanM"   value="<%= agstrKessanM%>">
	<INPUT type="hidden" name="hidNendoFlg"  value="<%= agintNendoFlg%>">
	<INPUT type="hidden" name="hidGetudoFlg" value="<%= agintGetudoFlg%>">
	<INPUT type="hidden" name="hidTimeCnt"   value="<%= apintCnt%>">
	<INPUT type="hidden" name="nextjyoken"   value="<%= request("nextjyoken")%>">
</FORM>

<FORM name="frmMidashi" action="Midashi.asp" target="fraMidashi" method="post" onsubmit="return false"> 
	<INPUT type="hidden" name="hidSkumi"      value="0">
	<INPUT type="hidden" name="hidSkyaku"     value="0">
	<INPUT type="hidden" name="hidSkin"       value="0">
	<INPUT type="hidden" name="hidOkumi"      value="0">
	<INPUT type="hidden" name="hidOkyaku"     value="0">
	<INPUT type="hidden" name="hidOkin"       value="0">
	<% 'ins-sta 2001/11/30 by にしむら %>
	<INPUT type="hidden" name="hidHiSouriage" value="<%= agHiSouriage%>">
	<INPUT type="hidden" name="hidHiJnuriage" value="<%= agHiJnuriage%>">
	<INPUT type="hidden" name="hidHiKei"      value="<%= agHiKei%>">
	<INPUT type="hidden" name="hidHiKumisu"   value="<%= agHiKumisu%>">
	<INPUT type="hidden" name="hidHiKyakusu"  value="<%= agHiKyakusu%>">
	<% 'ins-end 2001/11/30 %>
</FORM>
<SCRIPT language="javascript">
<!--
	//見出しを作成
	frmMidashi.submit();
-->
</SCRIPT>
</BODY>
	
</HTML>
<%	
	'出力回数を保持
	apintTimeCnt = apintCnt
	'正常終了
	SetHTML = SQL_SUCCESS
End Function

function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(整数9桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintNum
Dim apintKekka
Dim apintLen
	
	apintNum = CLng(xNum)
	select case len(apintNum)
	case 1,2,3
		apintKekka = apintNum
	case 6,5,4
		if clng(apintNum) < 0 and len(apintNum) = 4 then     '-対応
			apintKekka = xNum   
		else
		apintLen = len(apintNum) - 3
		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
		end if		
	case 7,8,9
		if clng(apintNum) < 0 and len(apintNum) = 7 then		'-対応
			apintKekka = left(apintNum,4) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 6
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		end if
	case 10,11,12
		if clng(apintNum) < 0 and len(apintNum) = 10 then		'-対応
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 9
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		end if
	end select 
	cfKanmaformat = apintKekka
end function

function cfRoundNumber(apcurNumber,apintKeta)
'************************************************************************
'*  関数名　　: function cfRoundNumber()
'*  版数　　　: 001
'*  機能概要　: 四捨五入をする
'*  引数　　　: apcurNumber(in) 変換対象数値
'*  　　　　　: apintKeta(in) 変換桁数	 1:1の桁　	2:10の桁		3:100の桁		
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/04/26 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim aplngRate		'桁数
Dim apResult		'変換後数値
Dim apResultInt

	'桁判定
	select case cint(apintKeta)
	case 2		'10の桁
		aplngRate = 10
	case 3		'100の桁
		aplngRate = 100
	case else	'1の桁
		aplngRate = 1
	end select
	apResult = Round(ccur(apcurNumber) * 10)
	apResultInt = (ccur(apResult) / 10) / ccur(aplngRate)
	
	'数値丸め
	if InStr(1,cstr(apResultInt),".")<>0 and right(apResultInt,1)="5" then
		apResult = Round(ccur(apResultInt)) + 1
	else
		apResult = Round(ccur(apResultInt))
	end if
	
	'数値設定
	cfRoundNumber = ccur(apResult) * ccur(aplngRate)
end function
%>
<%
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
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		case 2 
			apstrMsg = "企業マスタに必要なデータが存在しません"
		case 3 
			apstrMsg = "売上基本マスタに必要なデータが存在しません"
		case ELSE
			apstrMsg = "WKテーブルの作成に失敗しました"
	end select
	'HTML作成
	
	%>
	
	<body>
	<form action="../null.asp" target="fraMidashi" method="post" name="error" onsubmit="return false">
	<input type="hidden" name="null" value=""></form>
	<form action="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" name="frmError" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	<script language="javascript">
	<!--
		parent.fraMeisai.error.submit();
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
'*  引数　　　: 0:新規,1:更新
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/26 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "新規登録が正常に完了しました"
		case 1
			apstrMsg = "更新登録が正常に完了しました"
		case 2 
			apstrMsg = "入力データが存在しないため更新を行いませんでした。"
	end select
	'HTML作成
	
	%>	
	<body>
	<form action="../null.asp" target="fraMidashi" method="post" name="commit" onsubmit="return false">
	<input type="hidden" name="null" value=""></form>
	<form action="command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" name="frmCommit" target="fraCommand">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</form>
	<script language="javascript">
	<!--
		parent.fraMeisai.commit.submit();
		parent.fraCommand.location.href='command.asp?hidCommandPhase=0&hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>';
	-->
	</script>	
	</html>
<%
end sub%>
