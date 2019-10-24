<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../../common/dispStatus.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : Rev 7.11.7   新規作成  by 田村
'*  更新履歴　	  : Rev 9.7.2    ポケットフーズ2次フェーズ対応 by M.Iiduka
'*                : Rev 16.5.18  価格0円登録可能対応&バグ対応 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
function afDataSet(xjFlg)
{
	frmMeisai.hidKensakuHoukou.value=xjFlg
	
	//隠れ項目への値セット（通常ﾒﾆｭｰOFF/ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称）
	var xIndex;
	var jIdx;
	var aryMenuCnt;
	var xDidpCnt;
	var xTMenuOff; //通常ﾒﾆｭｰOFF
	var xKMenuNm;  //ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称
	
	xDidpCnt = Number(frmMeisai.hidDispCnt.value);
	aryMenuCnt = frmMeisai.hidMenuCntArray.value.split(",");

	xIndex = 0;
    //全サブメニューLOOP
    if(frmMeisai.hidDispMenuCnt.value == "1"){
		xTMenuOff = frmMeisai.chkTMenuOff.value;
		xKMenuNm = frmMeisai.txtKMenuNm.value;
    }else{
		xTMenuOff = frmMeisai.chkTMenuOff[0].value;
		xKMenuNm = frmMeisai.txtKMenuNm[0].value;
	}
	if(xDidpCnt == 0){
		frmMeisai.hidTMenuOff.value = xTMenuOff;
		frmMeisai.hidKMenuNm.value = xKMenuNm;
	}else{
		for(jIdx=0;jIdx<=xDidpCnt;jIdx++){
			frmMeisai.hidTMenuOff[jIdx].value = xTMenuOff;
			frmMeisai.hidKMenuNm[jIdx].value = xKMenuNm;
			if(Number(aryMenuCnt[xIndex])==1){
				if(aryMenuCnt.length>xIndex+1){
					xIndex = xIndex + 1;
					xTMenuOff = frmMeisai.chkTMenuOff[xIndex].value;
					xKMenuNm = frmMeisai.txtKMenuNm[xIndex].value;
				}
			}else{
				aryMenuCnt[xIndex] = Number(aryMenuCnt[xIndex]) - 1;
			}
		}
	}

}

function afSyokiBtn()
{
	<% if (cint(request("hidPushFlg"))=1) and cint(request("hidTirasiTaisyoKbn"))<>1 then %>
		parent.fraCommand.shiborikomiimg.disabled=false	
		//parent.fraCommand.fukusyaimg.disabled=false
		parent.fraCommand.document.shiborikomiimg.src="../../images/shiborikomi.gif";
		//parent.fraCommand.document.fukusyaimg.src="../../images/fukusya.gif";
	<% else	%>
		parent.fraCommand.shiborikomiimg.disabled=false	
		parent.fraCommand.document.shiborikomiimg.src="../../images/shiborikomi.gif";
	<% end if	%>
	
}
function afshiborikomiEndBtn()
{
	<% if (cint(request("hidPushFlg"))=1) and cint(request("hidTirasiTaisyoKbn"))<>1 then %>
		parent.fraCommand.shiborikomiimg.disabled=false;
		//parent.fraCommand.fukusyaimg.disabled=false;
		parent.fraCommand.koushinimg.disabled=false;
		parent.fraCommand.document.shiborikomiimg.src="../../images/shiborikomi.gif";
		//parent.fraCommand.document.fukusyaimg.src="../../images/fukusya.gif";
		parent.fraCommand.document.koushinimg.src="../../images/koushin.gif";
	<% else	%>	
		parent.fraCommand.shiborikomiimg.disabled=false;
		parent.fraCommand.koushinimg.disabled=false;
		parent.fraCommand.document.shiborikomiimg.src="../../images/shiborikomi.gif";
		parent.fraCommand.document.koushinimg.src="../../images/koushin.gif";
	<% end if	%>
}

//ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称設定(コピー：ﾒﾆｭｰ名称⇒ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称)
function afKMenuNmSet(xName,xIdx)
{
	if(frmMeisai.hidDispMenuCnt.value == "1"){
		frmMeisai.txtKMenuNm.value = xName;
	}else{
		frmMeisai.txtKMenuNm[xIdx].value = xName;
	}
}

//ｷｬﾝﾍﾟｰﾝkakaku設定(コピー：通常価格⇒ｷｬﾝﾍﾟｰﾝ価格)
function afKKakakuSet(xKakaku,xIdx)
{
	if(frmMeisai.hidDispCnt.value == "0"){
		frmMeisai.txtKyanpenKakaku.value = xKakaku;
	}else{
		frmMeisai.txtKyanpenKakaku[xIdx].value = xKakaku;
	}
}

//-->
</script>
<%

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintHyoujiKensu			'表示件数
	Dim agintTirasiSikibetuCd		'ﾁﾗｼ識別番号
	Dim agstrTirasiNm				'ﾁﾗｼ名称
	Dim agintSetteiTaisyo			'設定対象(0:業態,1:店舗)
	Dim agstrTaisyo					'選択対象名称(業態名or店舗名)
	Dim agstrMenuGrp				'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	Dim agstrMenuBmn				'ﾒﾆｭｰ部門
	Dim agintSettei					'設定(M_ｷｬﾝﾍﾟｰﾝ内 0:全て,1:設定済,2:未設定)
	Dim aglngMenuCdFrom				'ﾒﾆｭｰCD From
	Dim aglngMenuCdTo				'ﾒﾆｭｰCD To
	Dim agstrMenuNm					'ﾒﾆｭｰ名称
	Dim agintBunrui                 '分類
	Dim aglngTotalData				'データレコード数
	Dim agstrGetData()				'データ（配列）
	Dim agintResultData				'データ抽出結果
	Dim agintTirasiKbn				'ﾁﾗｼ区分
	Dim agstrUserID					'ユーザID
	Dim agstrSessionID				'ｾｯｼｮﾝID
	Dim agstrDateTime				'システム日付
	Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
	Dim agintPageSosu				'ページ総数
	Dim agintPage					'現在ページ
	Dim aglngRcdNum
	Dim agintHyojiGamenKbn			'検索画面表示画面区分(0:業態or店舗選択画面,1:業態or店舗確定画面)
	Dim agintPhase					'メインフェイズ
	Dim agintTenpoResultFlg			'店舗検索結果
	Dim agstrGetTenpoData()			'店舗検索ﾃﾞｰﾀ
	Dim aglngTotalTenpoCnt			'店舗検索ﾃﾞｰﾀ総数
	Dim agintSentakuBasyo			'店舗個別場所(0:1行目,1:2行目,～ )
	Dim agintSeniPhase				'0:ｷｬﾝﾍﾟｰﾝ商品設定, 1:販促ﾁﾗｼより遷移・新規, 2:販促ﾁﾗｼより遷移・更新
	                                '3:販促ﾁﾗｼより遷移・新規２回目以降, 4:販促ﾁﾗｼより遷移・更新２回目以降
	Dim agintFukusuKakaku			'初期表示時ｷｬﾝﾍﾟｰﾝ価格複数設定区分(ﾜｰｸ情報より)
	Dim agintFukusuKakakuTbl		'初期表示時ｷｬﾝﾍﾟｰﾝ価格複数設定区分(配列)
	Dim agintOldSetteiTaisyo		'前選択設定対象(0:業態 1:店舗)
	Dim agstrOldTaisyo				'前選択対象CD
	Dim agstrTaisyoCd				'複写用店舗CD(配列)
	Dim agstrTaisyoNm				'複写用店舗名(配列)
	Dim agstrFukusyaKensu()			'複写件数(配列)

	Const COL_WHITE = "#F8F8FF"				'白色
	Const COL_KOBETUTENPOCOLOR = "#9AFF9A"	'個別設定店舗色
	
	'メイン
	call asMain
	
	'DB接続解除
	Call cfCloseDatabase
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'ﾌｨｰﾙﾄﾞ設定
	agintSeniPhase = request("hidSeniPhase")					'販促ﾁﾗｼより遷移ﾌｪｰｽﾞ(0:ｷｬﾝﾍﾟｰﾝ商品設定 1:販促ﾁﾗｼ遷移(新規) 2:販促ﾁﾗｼ遷移(更新) 3:販促ﾁﾗｼ遷移ｷｬﾝｾﾙ時(新規) 4:販促ﾁﾗｼ遷移(ｷｬﾝｾﾙ時(更新) ))
																'1,3と2,4の違いgmfe90 kakunin.aspでﾎﾟｯﾌﾟｳｨﾝﾄﾞｳを出すかの判定で使用
	agintHyoujiKensu = Request("selHyoujiKensuList")			'表示件数
	agintTirasiSikibetuCd = Request("hidTirasiCd")				'ﾁﾗｼ識別番号
	agintOldSetteiTaisyo = request("hidOldSetteiKbn")			'前選択設定対象(0:業態,1:店舗)
	agstrOldTaisyo = request("hidOldSelTaisyo")					'前選択選択対象(選択業者or選択店舗)CD
	agintHyojiGamenKbn=Request("hidHyojiGamenKbn")				'検索画面表示画面区分(0:業態or店舗選択画面,1:業態or店舗確定画面)
	
	if cint(agintHyojiGamenKbn)=0 then
		agintSetteiTaisyo = Request("hidSetteiKbn")				'設定対象(0:業態,1:店舗)
		agstrTaisyo = Request("selTaisyo")						'選択対象(選択業者or選択店舗)CD
	else
		agintSetteiTaisyo = Request("hidSetteiTaisyo")			'設定対象(0:業態,1:店舗,2:全店)
		agstrTaisyo = Request("hidTaisyoCd")
	end if
	agstrMenuGrp = Request("selMenuGrpList")					'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	agstrMenuBmn = Request("selMenuBmnList")					'ﾒﾆｭｰ部門
	if InStr(agstrMenuBmn, "NOSELECT") <> 0 then				'選択無しを選択時 対象の全ﾒﾆｭｰ部門を抽出
		agstrMenuBmn="NOSELECT"
	end if
	agintSettei = Request("rdoSettei")							'設定(M_ｷｬﾝﾍﾟｰﾝ内 0:全て,1:設定済,2:未設定)
	aglngMenuCdFrom = Request("txtMenuCdFrom")					'ﾒﾆｭｰCD From
	aglngMenuCdTo = Request("txtMenuCdTo")						'ﾒﾆｭｰCD To
	agstrMenuNm = request("txtMenuNm")							'ﾒﾆｭｰ名称
	agintBunrui = request("hidBunruiSentaku")					'分類
	agstrSessionID = session.SessionID							'ｾｯｼｮﾝID
	agstrUserID	   = Session("LogonID")							'ﾕｰｻﾞｰID
	agstrDateTime = request("hidDateTime")						'ﾜｰｸ作成時間
	aglngKigyoCd = Session("wk_ComCD")							'ﾛｸﾞｲﾝ企業
	agintPhase = request("hidPhase")							'ﾌｪｰｽﾞ
	agintSentakuBasyo = request("hidPopSentakuBasyo")			'店舗個別選択場所(行目 、店舗個別設定時使用)
	agintFukusuKakaku = request("hidFukusuKakaku")				'初期表示時ｷｬﾝﾍﾟｰﾝ価格複数設定区分(ﾜｰｸ情報より)
	
'☆☆☆　Satus表示　☆☆☆☆
	if CStr(agintPhase) <> "5" then
		call csSetPGSTATUS_H()
	end if
'☆☆☆　Satus表示　☆☆☆☆

	'データベース接続
	if not(cfConnectDatabase) then
		call csClsPGSTATUS
		call asDisplayMsg(99,0)
		exit sub
	end if

	if CStr(agintPhase) <> "5" then
		call csSetPGSTATUS_Bar(5)
	end if

	select case agintPhase	

	case 0		'初期明細表示
		
		if not(afMakeWK()) then
			exit sub
		end if	
		
		if not (afGetData()) then
			exit sub
		end if
		
		call asEdithtml	
				

	case 1		'明細表示
			
		call csSetPGSTATUS_Bar(5)	
				
		if not (afUpdateWork()) then
			exit sub
		end if		
	
		if not (afGetData()) then
			exit sub
		end if	
			
		call asEdithtml
		
	case 2		'更新処理		
			
		call csSetPGSTATUS_Bar(5)	
		
		if not (afUpdateWork()) then
			exit sub
		end if
				
		if cint(agintSeniPhase)=0 then
			if not (afInsertData()) then				
				exit sub
			end if
		else
			if not (afUpdateWorkFlg()) then				
				exit sub
			end if
			call asClose
		end if
		
	case 3		'複写明細取得	
		
		if not (afGetFukusyaTenpo) then
			exit sub
		end if
			
		call asSelTenpo	
			
	case 4		'複写登録処理
			
		if cint(agintSeniPhase)=0 then
			if not (afFukusyaData()) then
				exit sub
			end if
		end if
		
	case 5		'ダウンロード
	
		if not (afDownLoad()) then
				exit sub
		end if

	end select

End sub
%>

<%
function afMakeWK()
'************************************************************************
'*  関数名　　: afMakeWK() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 7.11.7   新規作成 by 田村
'*            : Rev 9.7.2   ポケットフーズ2次フェーズ対応 by M.Iiduka
'*            : Rev 16.5.18 バグ修正(価格0円登録可能対応にて対応。ｷｬﾝﾍﾟｰﾝ期間に終了日が入っているとエラーになる対応) by tamura
'************************************************************************
Dim xIdx
Dim flg
Dim xstr
Dim xCnt
Dim xLoop
Dim xBunrui
Dim xKyanpenSta

	on error resume next
	
	afMakeWK=false	

	'ｷｬﾝﾍﾟｰﾝ開始日取得
	if instr(request("hidKikan"),"～") > 0 then
		xKyanpenSta = Format(CDate(trim(left(request("hidKikan"),instr(request("hidKikan"),"～") -1))), "yyyy/mm/dd")
	else
		xKyanpenSta = Format(CDate(trim(request("hidKikan"))), "yyyy/mm/dd")
	end if
	
	if aglngMenuCdFrom="" then
		aglngMenuCdFrom=0
	end if
	if aglngMenuCdTo="" then
		aglngMenuCdTo=99999999
	end if			
	'ﾁﾗｼ配布からの起動でないとき(2回目以降)
	'ﾁﾗｼ配布⇔ｷｬﾝﾍﾟｰﾝはワークを保持するため、ワーク削除できない。
	if cint(agintSeniPhase) <> 3 and cint(agintSeniPhase) <> 4 then 
		'WK削除
		xStr = "delete from WM_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " where SESSIONID = '" & agstrSessionID & "' and 作成日時 = '" & agstrDateTime & "'"
		
		objConn.execute xStr,xCnt
		if err<>0 then
			call csClsPGSTATUS
			call csOutputLogTxt(Err.Number,"afMakeWK(popmeisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			call asDisplayMsg(99,0)
			exit function
		end if	
	end if
	
	'WK作成処理
	xStr = "insert into WM_ｷｬﾝﾍﾟｰﾝ ( "
	xStr = xStr & " SESSIONID "
	xStr = xStr & ",作成日時 "
	xStr = xStr & ",企業CD "
	xStr = xStr & ",業態CD "
	xStr = xStr & ",店舗CD "
	xStr = xStr & ",ﾁﾗｼ識別番号 "
	xStr = xStr & ",販促区分 "
	xStr = xStr & ",販促区分名称 "
	xStr = xStr & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	xStr = xStr & ",ﾒﾆｭｰ部門CD "
	xStr = xStr & ",ﾒﾆｭｰCD "
	xStr = xStr & ",設定CD1 "
	xStr = xStr & ",設定CD1略称 "
	xStr = xStr & ",設定CD2 "
	xStr = xStr & ",設定CD2略称 "
	xStr = xStr & ",ﾒﾆｭｰ名称 "
	xStr = xStr & ",ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 "
	xStr = xStr & ",通常価格 "
	xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
	xStr = xStr & ",通常ﾒﾆｭｰ表示区分 "
	xStr = xStr & ",ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格 " 'ﾁﾗｼからの遷移時に使用⇒1:ワーク新規登録時にﾃﾞｰﾀ有 or ワーク更新時にﾃﾞｰﾀ有
	xStr = xStr & ") "
	
	if CStr(agintBunrui) = "4" then '全ての場合、全分類分のレコード作成
		xLoop = 3
	else '指定の分類のみレコード作成
		xLoop = 1
		xBunrui = agintBunrui
	end if
	
	for xIdx =1 to xLoop
		if CStr(xLoop)<>1 then 
			xBunrui = xIdx
			if CStr(xBunrui) <> "1" then 
				xStr = xStr & " union "			
			end if			
		end if
		xStr = xStr & " select W_ALL.* from ( " 
		xStr = xStr & " select WWM_ｷｬﾝﾍﾟｰﾝ.SESSIONID SESSIONID " 
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.作成日時 作成日時 " 
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.企業CD 企業CD " 
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.業態CD 業態CD "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.店舗CD 店舗CD "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 ﾁﾗｼ識別番号 "
		xStr = xStr & " ,isnull(WWM_ｷｬﾝﾍﾟｰﾝ.販促区分,0) 販促区分 "
		xStr = xStr & " ,case when isnull(WWM_ｷｬﾝﾍﾟｰﾝ.販促区分,0) = 1 then 'キャンペーン' else (case when isnull(WWM_ｷｬﾝﾍﾟｰﾝ.販促区分,0) = 2 then '引換' else (case when isnull(WWM_ｷｬﾝﾍﾟｰﾝ.販促区分,0) = 3 then '契約' else '' end) end) end 販促区分名称"
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ部門CD ﾒﾆｭｰ部門CD "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD ﾒﾆｭｰCD "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.設定CD1 設定CD1 "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.設定名略称 設定名略称 "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.設定CD2 設定CD2 "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.設定名略称2 設定名略称2 "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称 ﾒﾆｭｰ名称 "
		xStr = xStr & " ,isnull(WWM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称,'') ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.通常価格 通常価格 "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格 ｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & " ,isnull(WWM_ｷｬﾝﾍﾟｰﾝ.通常ﾒﾆｭｰ表示区分,0) 通常ﾒﾆｭｰ表示区分 "
		xStr = xStr & " ,WWM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格 ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & " from ("	
		xStr = xStr & " select '" & agstrSessionID & "'as SESSIONID "
		xStr = xStr & " ,'" & agstrDateTime & "'as 作成日時 "
		xStr = xStr & " ,VM_ﾒﾆｭｰ構成.企業CD " 
		if agintSetteiTaisyo=0 then		'業態
			xStr = xStr & " ,VM_ﾒﾆｭｰ構成.業態CD "
			xStr = xStr & ", 0 as 店舗CD"
		else		'店舗
			xStr = xStr & ", 0 as 業態CD "
			xStr = xStr & " ,M_店舗.店舗CD "
		end if
		select case cint(agintSeniPhase)
			case 0,2,4	 'ｷｬﾝﾍﾟｰﾝ商品設定より遷移 + 販促ﾁﾗｼ更新より遷移
				xStr = xStr & "," & agintTirasiSikibetuCd & " as ﾁﾗｼ識別番号 "
			case else    '販促ﾁﾗｼ新規登録より遷移
				xStr = xStr & ",0 as ﾁﾗｼ識別番号 "
		end select
		xStr = xStr & " ," & xBunrui & " as 販促区分 "
		xStr = xStr & " ,VM_ﾒﾆｭｰ構成.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
		xStr = xStr & " ,VM_ﾒﾆｭｰ構成.ﾒﾆｭｰ部門CD "
		xStr = xStr & " ,M_ﾒﾆｭｰ価格.ﾒﾆｭｰCD "
		xStr = xStr & " ,M_ﾒﾆｭｰ価格.設定CD1 "
		xStr = xStr & " ,VM_ﾒﾆｭｰ構成.設定名略称 "
		xStr = xStr & " ,M_ﾒﾆｭｰ価格.設定CD2 "
		xStr = xStr & " ,VM_ﾒﾆｭｰ構成.設定名略称2 "
		xStr = xStr & " ,M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ名称 "
		select case cint(agintSeniPhase)
			case 0,2,4	'ｷｬﾝﾍﾟｰﾝ商品設定より遷移 + 販促ﾁﾗｼ更新より遷移
				xStr = xStr & " ,M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称 as ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 "
			case else
				xStr = xStr & ",'' as ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 "
		end select
		xStr = xStr & " ,case when 予約日 <= '" & xKyanpenSta & "' then 新売価 else 売価 end as 通常価格 "
		select case cint(agintSeniPhase)
			case 0,2,4	 'ｷｬﾝﾍﾟｰﾝ商品設定より遷移 + 販促ﾁﾗｼ更新より遷移
				xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格 "
				xStr = xStr & " ,M_ｷｬﾝﾍﾟｰﾝ.通常ﾒﾆｭｰ表示区分 "
			case else    '販促ﾁﾗｼ新規登録より遷移
				xStr = xStr & ",null as ｷｬﾝﾍﾟｰﾝ価格 "
				xStr = xStr & ",0 as 通常ﾒﾆｭｰ表示区分 "
		end select
		xStr = xStr & " from VM_ﾒﾆｭｰ構成 "
		xStr = xStr & " left join M_ﾒﾆｭｰ詳細  "
		xStr = xStr & " on VM_ﾒﾆｭｰ構成.企業CD=M_ﾒﾆｭｰ詳細.企業CD "
		xStr = xStr & " and VM_ﾒﾆｭｰ構成.業態CD=M_ﾒﾆｭｰ詳細.業態CD "
		xStr = xStr & " and VM_ﾒﾆｭｰ構成.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD "
		xStr = xStr & " left join M_ﾒﾆｭｰ価格 "
		xStr = xStr & " on VM_ﾒﾆｭｰ構成.企業CD=M_ﾒﾆｭｰ価格.企業CD "
		xStr = xStr & " and VM_ﾒﾆｭｰ構成.業態CD=M_ﾒﾆｭｰ価格.業態CD "
		xStr = xStr & " and isnull(VM_ﾒﾆｭｰ構成.設定CD,0)=M_ﾒﾆｭｰ価格.設定CD1 "
		xStr = xStr & " and isnull(VM_ﾒﾆｭｰ構成.設定CD2,0)=M_ﾒﾆｭｰ価格.設定CD2 "
		xStr = xStr & " and M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD=M_ﾒﾆｭｰ価格.ﾒﾆｭｰCD "
		if agintSetteiTaisyo<>0 then		'店舗
			xStr = xStr & " left join M_店舗 "
			xStr = xStr & " on VM_ﾒﾆｭｰ構成.企業CD=M_店舗.企業CD "
			xStr = xStr & " and VM_ﾒﾆｭｰ構成.業態CD=M_店舗.業態CD "
		end if
		select case cint(agintSeniPhase)
			case 0,2,4	'ｷｬﾝﾍﾟｰﾝ商品設定より遷移 + 販促ﾁﾗｼ更新より遷移
				xStr = xStr & " left join (select * from M_ｷｬﾝﾍﾟｰﾝ where 企業CD=" & aglngKigyoCd
				xStr = xStr & " and ﾁﾗｼ識別番号= " & agintTirasiSikibetuCd
				xStr = xStr & " and 販促区分=" & xBunrui		
				if agintSetteiTaisyo=0 then		'業態
					xStr = xStr & " and 業態CD<>0)M_ｷｬﾝﾍﾟｰﾝ "
				else
					xStr = xStr & " and 業態CD=0)M_ｷｬﾝﾍﾟｰﾝ "
				end if
				xStr = xStr & " on M_ﾒﾆｭｰ価格.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
				if agintSetteiTaisyo=0 then		'業態
					xStr = xStr & " and M_ﾒﾆｭｰ価格.業態CD=M_ｷｬﾝﾍﾟｰﾝ.業態CD "
				else
					xStr = xStr & " and M_店舗.店舗CD=M_ｷｬﾝﾍﾟｰﾝ.店舗CD "
				end if
				xStr = xStr & "	and M_ﾒﾆｭｰ価格.ﾒﾆｭｰCD=M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD "
				xStr = xStr & "	and M_ﾒﾆｭｰ価格.設定CD1=M_ｷｬﾝﾍﾟｰﾝ.設定CD1 "
				xStr = xStr & " and M_ﾒﾆｭｰ価格.設定CD2=M_ｷｬﾝﾍﾟｰﾝ.設定CD2 "
		end select
		if agintSetteiTaisyo<>0 then		'店舗のみ
		'未使用ﾒﾆｭｰ削除
			xStr = xStr & " left join (select 企業CD,店舗CD,ﾒﾆｭｰCD "
			xStr = xStr & " from M_店舗未使用ﾒﾆｭｰ where 企業CD=" & aglngKigyoCd
			xStr = xStr & " and 店舗CD in (" & agstrTaisyo & "))M_店舗未使用ﾒﾆｭｰ "
			xStr = xStr & " on M_ﾒﾆｭｰ価格.企業CD=M_店舗未使用ﾒﾆｭｰ.企業CD "
			xStr = xStr & " and M_店舗.店舗CD=M_店舗未使用ﾒﾆｭｰ.店舗CD "
			xStr = xStr & " and M_ﾒﾆｭｰ価格.ﾒﾆｭｰCD=M_店舗未使用ﾒﾆｭｰ.ﾒﾆｭｰCD "
		end if
		xStr = xStr & " where M_ﾒﾆｭｰ価格.企業CD= " & aglngKigyoCd
		if agintSetteiTaisyo=0 then		'業態
			xStr = xStr & " and M_ﾒﾆｭｰ価格.業態CD in (" & agstrTaisyo & ")"
		else
			xStr = xStr & " and M_店舗.店舗CD in (" & agstrTaisyo & ")"
		end if
		if agstrMenuGrp<>"" and agstrMenuGrp<>"NOSELECT" then
			xStr = xStr & " and VM_ﾒﾆｭｰ構成.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=" & agstrMenuGrp
		end if
		if agstrMenuBmn<>"" and agstrMenuBmn<>"NOSELECT" then
			xStr = xStr & " and VM_ﾒﾆｭｰ構成.ﾒﾆｭｰ部門CD in (" & agstrMenuBmn & ")"
		end if					
		xStr = xStr & " and M_ﾒﾆｭｰ価格.ﾒﾆｭｰCD between " & aglngMenuCdFrom & " and " & aglngMenuCdTo

		if agintSetteiTaisyo<>0 then		'店舗
			xStr = xStr & " and M_店舗未使用ﾒﾆｭｰ.ﾒﾆｭｰCD is null "
		end if
		xStr = xStr & ") as WWM_ｷｬﾝﾍﾟｰﾝ "

		if CStr(Request("hidBunruiSentaku")) = "4" then '分類：全て（閲覧ﾓｰﾄﾞ）・・・登録データのみ表示
			xStr = xStr & " where WWM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格 is not null "
			if agstrMenuNm <> "" then
				xStr = xStr & " and WWM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称 like '%" & agstrMenuNm & "%'"
			end if
		else
			if agstrMenuNm <> "" then
				xStr = xStr & " where WWM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称 like '%" & agstrMenuNm & "%'"
			end if
		end if
		
		
		xStr = xStr & " ) as W_ALL "
		
		if cint(agintSeniPhase) = 3 or cint(agintSeniPhase) = 4 then 'ﾁﾗｼ配布から(2回目以降)の起動でないとき
			xStr = xStr & "left join (select SESSIONID,作成日時,企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,販促区分,ﾒﾆｭｰCD from WM_ｷｬﾝﾍﾟｰﾝ "
			xStr = xStr & "           group by SESSIONID,作成日時,企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,販促区分,ﾒﾆｭｰCD)WM_ｷｬﾝﾍﾟｰﾝ "
			xStr = xStr & "on W_ALL.SESSIONID = WM_ｷｬﾝﾍﾟｰﾝ.SESSIONID and W_ALL.作成日時 = WM_ｷｬﾝﾍﾟｰﾝ.作成日時 "
			xStr = xStr & "and W_ALL.企業CD = WM_ｷｬﾝﾍﾟｰﾝ.企業CD and W_ALL.業態CD = WM_ｷｬﾝﾍﾟｰﾝ.業態CD "
			xStr = xStr & "and W_ALL.店舗CD = WM_ｷｬﾝﾍﾟｰﾝ.店舗CD and W_ALL.ﾒﾆｭｰCD = WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD "
			xStr = xStr & "and W_ALL.ﾁﾗｼ識別番号 = WM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 and W_ALL.販促区分 = WM_ｷｬﾝﾍﾟｰﾝ.販促区分 "
			xStr = xStr & "where WM_ｷｬﾝﾍﾟｰﾝ.販促区分 is null "
		end if
		
		'設定済、未設定の判定は、select時に行う。
		
	next

	objConn.execute xStr,xCnt
	if err<>0 then
		call csClsPGSTATUS
		call csOutputLogTxt(Err.Number,"afMakeWK(popmeisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
		call asDisplayMsg(99,0)
		exit function
	end if	


	call csSetPGSTATUS_Bar(5)	

	afMakeWK=true

end function
%>
<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴  : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim xIdx
Dim flg
Dim xCnt

	on error resume next

	afGetData=false

	call csSetPGSTATUS_Bar(5)	
	
	xStr = "select W_ALL.通常ﾒﾆｭｰ表示区分,W_ALL.ﾒﾆｭｰCD,W_ALL.ﾒﾆｭｰ名称,W_ALL.ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称"
	xStr = xStr & ",W_ALL.設定CD1,W_ALL.設定CD1略称,W_ALL.設定CD2,W_ALL.設定CD2略称,W_ALL.通常価格"
	xStr = xStr & ",W_ALL.ｷｬﾝﾍﾟｰﾝ価格,W_ALL.販促区分,W_ALL.販促区分名称 "
	xStr = xStr & "from ("
'	xStr = xStr & " select WWM_ｷｬﾝﾍﾟｰﾝ.通常ﾒﾆｭｰ表示区分,WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD,WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称,WWM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称"
'	xStr = xStr & ",WM_ｷｬﾝﾍﾟｰﾝ.設定CD1,WM_ｷｬﾝﾍﾟｰﾝ.設定CD1略称,WM_ｷｬﾝﾍﾟｰﾝ.設定CD2,WM_ｷｬﾝﾍﾟｰﾝ.設定CD2略称,WM_ｷｬﾝﾍﾟｰﾝ.通常価格"
'	xStr = xStr & ",WM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格,WM_ｷｬﾝﾍﾟｰﾝ.販促区分 "
'	xStr = xStr & ",WM_ｷｬﾝﾍﾟｰﾝ.SESSIONID,WM_ｷｬﾝﾍﾟｰﾝ.作成日時,WM_ｷｬﾝﾍﾟｰﾝ.企業CD,WM_ｷｬﾝﾍﾟｰﾝ.業態CD,WM_ｷｬﾝﾍﾟｰﾝ.店舗CD,WM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
	xStr = xStr & " select WM_ｷｬﾝﾍﾟｰﾝ.SESSIONID,WM_ｷｬﾝﾍﾟｰﾝ.作成日時,WM_ｷｬﾝﾍﾟｰﾝ.企業CD,WM_ｷｬﾝﾍﾟｰﾝ.業態CD,WM_ｷｬﾝﾍﾟｰﾝ.店舗CD"
	xStr = xStr & ",WM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号,WM_ｷｬﾝﾍﾟｰﾝ.販促区分,WM_ｷｬﾝﾍﾟｰﾝ.販促区分名称 "
	xStr = xStr & ",WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ部門CD,WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD,WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称,WWM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称"
	xStr = xStr & ",WM_ｷｬﾝﾍﾟｰﾝ.設定CD1,WM_ｷｬﾝﾍﾟｰﾝ.設定CD1略称,WM_ｷｬﾝﾍﾟｰﾝ.設定CD2,WM_ｷｬﾝﾍﾟｰﾝ.設定CD2略称"
	xStr = xStr & ",WM_ｷｬﾝﾍﾟｰﾝ.通常価格,WM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝ価格,WWM_ｷｬﾝﾍﾟｰﾝ.通常ﾒﾆｭｰ表示区分 "
	xStr = xStr & " from WM_ｷｬﾝﾍﾟｰﾝ "
	xStr = xStr & " left join (select SESSIONID,作成日時,販促区分,ﾒﾆｭｰCD,企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号 "
	xStr = xStr & "            ,max(isnull(通常ﾒﾆｭｰ表示区分,0)) as 通常ﾒﾆｭｰ表示区分,max(isnull(ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称,'')) as ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称"
	xStr = xStr & "            from WM_ｷｬﾝﾍﾟｰﾝ group by SESSIONID,作成日時,販促区分,ﾒﾆｭｰCD,企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号) WWM_ｷｬﾝﾍﾟｰﾝ "
	xStr = xStr & " on WM_ｷｬﾝﾍﾟｰﾝ.SESSIONID = WWM_ｷｬﾝﾍﾟｰﾝ.SESSIONID "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.作成日時 = WWM_ｷｬﾝﾍﾟｰﾝ.作成日時 "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.販促区分 = WWM_ｷｬﾝﾍﾟｰﾝ.販促区分"
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD = WWM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD"
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.企業CD=WWM_ｷｬﾝﾍﾟｰﾝ.企業CD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.業態CD=WWM_ｷｬﾝﾍﾟｰﾝ.業態CD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.店舗CD=WWM_ｷｬﾝﾍﾟｰﾝ.店舗CD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=WWM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
	xStr = xStr & " where WM_ｷｬﾝﾍﾟｰﾝ.SESSIONID = '" & agstrSessionID & "' and WM_ｷｬﾝﾍﾟｰﾝ.作成日時 = '" & agstrDateTime & "'"
	
	'◆◆◆◆◆◆◆◆【ﾁﾗｼ配布⇔ｷｬﾝﾍﾟｰﾝ】の場合はワークを保持するため、常に検索条件で絞り込み。
	'◆◆◆◆◆◆◆◆ワーク作成時に絞り込まれてデータが作られるわけではない。
	'①分類
	if CInt(agintSeniPhase) <> 0 then
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.販促区分 = " & Request("hidBunruiSentaku")
	end if
	if agintHyojiGamenKbn = 0 then		'業態or店舗選択画面
		'②設定対象：業態
		if agintSetteiTaisyo = 0 then
			xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.業態CD = " & agstrTaisyo
		'③設定対象：店舗
		else 
			xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.店舗CD = " & agstrTaisyo
		end if
	end if
	'④ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	if agstrMenuGrp<>"" and agstrMenuGrp<>"NOSELECT" then
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD=" & agstrMenuGrp
	end if
	'⑤ﾒﾆｭｰ部門
	if agstrMenuBmn<>"" and agstrMenuBmn<>"NOSELECT" then
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ部門CD in (" & agstrMenuBmn & ")"
	end if	
	'⑥ﾒﾆｭｰCD
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD between " & aglngMenuCdFrom & " and " & aglngMenuCdTo
	'⑦ﾒﾆｭｰ名称
	if agstrMenuNm <> "" then
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称 like '%" & agstrMenuNm & "%'"
	end if
	'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
	
	xStr = xStr & ") W_ALL "
	
	if CStr(Request("rdoSettei")) = "1" then 'ｷｬﾝﾍﾟｰﾝ設定：設定済
		xStr = xStr & "inner join (select SESSIONID,作成日時,企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,販促区分,ﾒﾆｭｰCD  from WM_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & "            where ｷｬﾝﾍﾟｰﾝ価格 is not null or isnull(ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格,0) <> 0 "
		xStr = xStr & "            group by SESSIONID,作成日時,企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,販促区分,ﾒﾆｭｰCD) WM_ｷｬﾝﾍﾟｰﾝSUB "
		xStr = xStr & "on W_ALL.SESSIONID=WM_ｷｬﾝﾍﾟｰﾝSUB.SESSIONID "
		xStr = xStr & "and W_ALL.作成日時=WM_ｷｬﾝﾍﾟｰﾝSUB.作成日時 "
		xStr = xStr & "and W_ALL.企業CD=WM_ｷｬﾝﾍﾟｰﾝSUB.企業CD "
		xStr = xStr & "and W_ALL.業態CD=WM_ｷｬﾝﾍﾟｰﾝSUB.業態CD "
		xStr = xStr & "and W_ALL.店舗CD=WM_ｷｬﾝﾍﾟｰﾝSUB.店舗CD "
		xStr = xStr & "and W_ALL.ﾁﾗｼ識別番号=WM_ｷｬﾝﾍﾟｰﾝSUB.ﾁﾗｼ識別番号 "
		xStr = xStr & "and W_ALL.販促区分=WM_ｷｬﾝﾍﾟｰﾝSUB.販促区分 "
		xStr = xStr & "and W_ALL.ﾒﾆｭｰCD=WM_ｷｬﾝﾍﾟｰﾝSUB.ﾒﾆｭｰCD "
	end if
	if CStr(Request("rdoSettei")) = "2" then 'ｷｬﾝﾍﾟｰﾝ設定：未設定
		xStr = xStr & "left join "
		xStr = xStr & "(select SESSIONID,作成日時,MAX(ｷｬﾝﾍﾟｰﾝ価格) ｷｬﾝﾍﾟｰﾝ価格,MAX(ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格) ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & ",企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,販促区分,ﾒﾆｭｰCD "
		xStr = xStr & "from WM_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & "group by SESSIONID,作成日時,企業CD,業態CD,店舗CD,ﾁﾗｼ識別番号,販促区分,ﾒﾆｭｰCD) WM_ｷｬﾝﾍﾟｰﾝSUB "
		xStr = xStr & "on W_ALL.SESSIONID=WM_ｷｬﾝﾍﾟｰﾝSUB.SESSIONID "
		xStr = xStr & "and W_ALL.作成日時=WM_ｷｬﾝﾍﾟｰﾝSUB.作成日時 "
		xStr = xStr & "and W_ALL.企業CD=WM_ｷｬﾝﾍﾟｰﾝSUB.企業CD "
		xStr = xStr & "and W_ALL.業態CD=WM_ｷｬﾝﾍﾟｰﾝSUB.業態CD "
		xStr = xStr & "and W_ALL.店舗CD=WM_ｷｬﾝﾍﾟｰﾝSUB.店舗CD "
		xStr = xStr & "and W_ALL.ﾁﾗｼ識別番号=WM_ｷｬﾝﾍﾟｰﾝSUB.ﾁﾗｼ識別番号 "
		xStr = xStr & "and W_ALL.販促区分=WM_ｷｬﾝﾍﾟｰﾝSUB.販促区分 "
		xStr = xStr & "and W_ALL.ﾒﾆｭｰCD=WM_ｷｬﾝﾍﾟｰﾝSUB.ﾒﾆｭｰCD "
		xStr = xStr & "where WM_ｷｬﾝﾍﾟｰﾝSUB.ｷｬﾝﾍﾟｰﾝ価格 is null "
		xStr = xStr & "or WM_ｷｬﾝﾍﾟｰﾝSUB.ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格 is null "
	end if

	xStr = xStr & " order by W_ALL.販促区分,W_ALL.ﾒﾆｭｰCD,W_ALL.設定CD1,W_ALL.設定CD2 "
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	agintResultData = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrGetData,false)				

	select case agintResultData
		case SQL_DATA_NONE
		'データ無し処理
			call csClsPGSTATUS
			call asDisplayMsg(11,0)
			exit function
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call csClsPGSTATUS
			call asDisplayMsg(12,8)
			exit function
		case SQL_NG
		'エラー時の処理
			call csClsPGSTATUS
			call csOutputLogTxt(Err.Number,"afGetData(popmeisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			call asDisplayMsg(99,0)
			exit function
	end select	

	'ｷｬﾝﾍﾟｰﾝ価格複数設定区分セット
	agintFukusuKakaku=""
	for xIdx=0 to Ubound(agstrGetData,2)
		if cint(agstrGetData(3,xIdx))=cint(agstrGetData(4,xIdx)) then
			agintFukusuKakaku=agintFukusuKakaku & "," & 0
		else
			agintFukusuKakaku=agintFukusuKakaku & "," & 1
		end if
	next
	agintFukusuKakaku=mid(agintFukusuKakaku,2)

	call csSetPGSTATUS_Bar(5)			
	call csSetPGSTATUS_F()
	call csClsPGSTATUS


	afGetData=true

end function
%>
<%
Function afDownLoad()
'************************************************************************
'*  関数名　　: afDownLoad() 
'*  版数　　　: 001
'*  機能概要　: ダウンロード実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/02 Rev 9.7.2 新規作成 by M.Iiduka
'************************************************************************
Dim apintRecCnt
Dim agstrCsvData()
Dim agstrTblData()		'検索結果ﾃﾞｰﾀ
Dim aglngTotalData		'検索ﾃﾞｰﾀ総数
On Error Resume Next

Dim apstrHeadder(1,11)	'ﾍｯﾀﾞｰ情報
	
	afDownLoad = False	'戻り値初期化
	
	'**ﾍｯﾀﾞｰ情報**
	apstrHeadder(0, 0)="企業CD"
	apstrHeadder(0, 1)="店舗CD"
	apstrHeadder(0, 2)="識別番号"
	apstrHeadder(0, 3)="分類"
	apstrHeadder(0, 4)="通常メニューOFF"
	apstrHeadder(0, 5)="メニューCD"
	apstrHeadder(0, 6)="メニュー名称"
	apstrHeadder(0, 7)="キャンペーンメニュー名称"
	apstrHeadder(0, 8)="サイズ"
	apstrHeadder(0, 9)="生地/ソース"
	apstrHeadder(0, 10)="通常価格"
	apstrHeadder(0, 11)="キャンペーン価格"
		
	apstrHeadder(1, 0)="0"
	apstrHeadder(1, 1)="0"
	apstrHeadder(1, 2)="0"
	apstrHeadder(1, 3)="1"
	apstrHeadder(1, 4)="0"
	apstrHeadder(1, 5)="0"
	apstrHeadder(1, 6)="1"
	apstrHeadder(1, 7)="1"
	apstrHeadder(1, 8)="1"
	apstrHeadder(1, 9)="1"
	apstrHeadder(1, 10)="0"
	apstrHeadder(1, 11)="0"
	
	'xStr = " select WWM_ｷｬﾝﾍﾟｰﾝ.通常ﾒﾆｭｰ表示区分,WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD,WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰ名称,WM_ｷｬﾝﾍﾟｰﾝ.ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称"
	xStr = " select 企業CD,店舗CD,ﾁﾗｼ識別番号 "
	xStr = xStr & ",case when isnull(販促区分,0) = 1 then 'キャンペーン' else (case when isnull(販促区分,0) = 2 then '引換' else (case when isnull(販促区分,0) = 3 then '契約' else '' end) end) end "
	xStr = xStr & ",通常ﾒﾆｭｰ表示区分,ﾒﾆｭｰCD,メニュー名称,ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称,設定CD1略称,設定CD2略称,通常価格,ｷｬﾝﾍﾟｰﾝ価格"
	xStr = xStr & " from WM_ｷｬﾝﾍﾟｰﾝ "
	xStr = xStr & " where SESSIONID = '" & agstrSessionID & "' and 作成日時 = '" & agstrDateTime & "'"
	xStr = xStr & " and ｷｬﾝﾍﾟｰﾝ価格 is not null "
	xStr = xStr & " order by 販促区分,ﾒﾆｭｰCD,設定CD1,設定CD2 "

	Select case cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,False)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'ﾃﾞｰﾀ無し処理
		Exit Function
	Case SQL_NG
	'エラー時の処理
		call csOutputLogTxt(Err.Number,"afDownLoad(popmeisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
		call asDisplayMsg(99,0)
		exit function
	End Select
	
	'**CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出**	
	Call csDownLoad(apstrHeadder,agstrTblData,"キャンペーン",False,False)
	
	afDownLoad = true		'戻り値セット

End Function
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名	     : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2007/11/017 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	 : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xIdx
Dim xCount
Dim xAllCount
Dim xKeyCount
Dim apstrTirasiHani
Dim apintSetteiTaisyo
Dim agstrSelTaisyoTbl
Dim apZenTenpoSu	'全店舗数
Dim apStrKyanpenKakaku
Dim apintBunrui     '分類（分岐用）
Dim apintKeyCd      'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD + ﾒﾆｭｰ部門CD + ﾒﾆｭｰCD（分岐用）
Dim apstrMenuCnt    'ﾒﾆｭｰ数保存変数
Dim aparyMenuCnt    'ﾒﾆｭｰ数保存配列
Dim xCheck

%>
<body 
onload="if(frmMeisai.hidBunruiSentaku.value==4){parent.fraCommand.koushinimg.disabled=true;parent.fraCommand.koushinimg.src='../../images/koushin_disable.gif';}">
	<% 
	'ページ判定処理
	select case agintResultData
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
		
	agintPage=aglngRcdNum/CInt(agintHyoujiKensu)+1
	agintPageSosu=(aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu)
	
	agstrSelTaisyoTbl=split(agstrTaisyo,",")
	
	apZenTenpoSu=ubound(agstrSelTaisyoTbl)+1
	
	if agintResultData <> BUTTON_NONE then	'前、次ボタン有無
		%>
		<table WIDTH="960px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" >
			<tr ALIGN="left">
				<td width="300px" NOWRAP align="right" height="27px" valign="center">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> style="width:100% height=:100%" 
					onclick="frmMeisai.hidPhase.value=1;if(parent.fraCommand.afKyanpenKakakuChk()){afDataSet(2);frmMeisai.submit();}">
				</td>
				<td width="250px" NOWRAP>
					<table WIDTH="100%" ALIGN="center" height="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
						<tr>
							<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
								<font color="white">件数：</font>
								<font color="white"><strong><% = aglngTotalData %></strong></font>
								<font color="white">件（
									<select name="selPage" style="HEIGHT: 22px; WIDTH: 40px" 
									onchange="frmMeisai.hidPhase.value=1;if(parent.fraCommand.afKyanpenKakakuChk()){frmMeisai.hidSelectKensuIndex.value=this.selectedIndex;afDataSet(1);MovePage(this.value);}else{this.selectedIndex=frmMeisai.hidSelectKensuIndex.value;}">
									<% for xIdx=1 to agintPageSosu %>
										<% if (xIdx = cint(agintPage)) then %>
											<option value="<%=xIdx%>" selected><%=xIdx%></option>
										<%else%>
											<option value="<%=xIdx%>"><%=xIdx%></option>
										<% end if %>
									<% next	%>
									</select>
								 / <% = agintPageSosu %>ページ)</font>
							</td>
						</tr>
					</table>
						
				</td>
				<td width="300px" NOWRAP align="left" height="27px" valign="center">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> 
					onclick="frmMeisai.hidPhase.value=1;if(parent.fraCommand.afKyanpenKakakuChk()){afDataSet(1);frmMeisai.submit();}">
				</td>
				<%
				if CStr(Request("hidBunruiSentaku")) = "4" then '分類：全て（閲覧ﾓｰﾄﾞ）
				%>
					<td width="110px" NOWRAP align="right" height="27px" valign="center">
						<input type="button" value="ダウンロード" id="btnDownload" name="btnDownload" style="width:100% height=:100%" onclick="frmMeisai.hidPhase.value=5;frmMeisai.submit();">
					</td>
				<%
				else
				%>
					<td width="110" align="left" nowrap>
						<table nowrap BORDER="0" CELLSPACING="0" CELLPADDING="0">
							<tr height="10px"><td></td></tr>
						</table>
					</td>
				<%
				end if
				%>
			</tr>
		</table>
		<%
	else
	%>	
		<table WIDTH="960px" ALIGN="center"  ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="300px">
				</td>
				<td width="250px"   align="center"  height="25px">
					<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
						<tr>
							<td align="center"width="60%" bgcolor="<% = MASTER_TABLE_TITLE %>" >
								<font color="white">件数：</font>
								<font color="white"><strong><% = aglngTotalData %></strong></font>
								<font color="white">件（
									<select name="selPage" style="HEIGHT: 22px; WIDTH: 40px" 
									onchange="frmMeisai.hidPhase.value=1;if(parent.fraCommand.afKyanpenKakakuChk()){afDataSet(1);MovePage(this.value);}">
									<% for xIdx=1 to agintPageSosu %>
										<% if (xIdx = cint(agintPage)) then %>
											<option value="<%=xIdx%>" selected><%=xIdx%></option>
										<%else%>
											<option value="<%=xIdx%>"><%=xIdx%></option>
										<% end if %>
									<% next	%>
									</select>
								 / <% = agintPageSosu %>ページ)</font>
							</td>
						</tr>
					</table>
				</td>
				<%
				if CStr(Request("hidBunruiSentaku")) = "4" then '分類：全て（閲覧ﾓｰﾄﾞ）
				%>
					<td width="410px" NOWRAP align="right" height="27px" valign="center">
						<input type="button" value="ダウンロード" id="btnDownload" name="btnDownload" style="width:100% height=:100%" onclick="frmMeisai.hidPhase.value=5;frmMeisai.submit();">
					</td>
				<%
				else
				%>
					<td width="410px" align="left" nowrap>
						<table nowrap BORDER="0" CELLSPACING="0" CELLPADDING="0">
							<tr height="10px"><td></td></tr>
						</table>
					</td>
				<%
				end if
				%>
			</tr>
		</table>
	<% end if	%>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center">
	<tr align="center">
		<td NOWRAP align="center">			
		<form action="popmeisai.asp" method="post" name="frmMeisai" target="_self" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="1">
			<table WIDTH="960px" height="22px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">通常ﾒﾆｭｰ<br>OFF</font></td>
					<td width="300px" height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
					<td width="300px" height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称</font></td>
					<td width="50px" height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">サイズ</font></td>
					<td width="50px" height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">生地/<br>ソース</font>
					<td width="100px" height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">通常価格</font></td>
					<td width="80px" height="22px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｷｬﾝﾍﾟｰﾝ価格</font>
				</tr>
			<% 
			   'ﾒﾆｭｰ数保存変数の作成
			   apintKeyCd = agstrGetData(1,0) & agstrGetData(10,0) 
			   xCount = 0
			   apstrMenuCnt = ""
			   xAllCount = 1
			   for xIdx=0 to Ubound(agstrGetData,2)
					if CStr(apintKeyCd) <> CStr(agstrGetData(1,xIdx) & agstrGetData(10,xIdx)) then
						apstrMenuCnt = apstrMenuCnt + CStr(xCount) + ","
						xCount = 0
						apintKeyCd = agstrGetData(1,xIdx) & agstrGetData(10,xIdx) 
						xAllCount = xAllCount + 1
					end if
					xCount = xCount + 1
			   next
			   apstrMenuCnt = apstrMenuCnt + CStr(xCount)
			   aparyMenuCnt = Split(apstrMenuCnt,",",xAllCount)
						
			   '分類（分岐用）の初期化
			   apintBunrui = agstrGetData(10,0)
			   
			   'Key
			   xKeyCount = 0
			   xCount = 0
			
			   for xIdx=0 to Ubound(agstrGetData,2)	%>
			<%
				'通常メニューON/OFF設定
				xCheck = ""
				if CStr(agstrGetData(0,xIdx)) = "1" then
					xCheck = "checked"
				end if
				
				if xIdx = 0 or CStr(apintBunrui) <> CStr(agstrGetData(10,xIdx)) then	
			%>
				<!-- 分類タイトル表示-->
				<tr>
					<td height="22px" align="left" bgcolor="<% = MASTER_TABLE_SUBFIELD %>" colspan=7>
						<font color="white">&nbsp;分類：<%=agstrGetData(11,xIdx)%></font>
					</td>
				</tr>
			<%
				end if
				apintBunrui = agstrGetData(10,xIdx)
			%>
				<tr>
			<%		
				if xKeyCount = 0 then
					xKeyCount = aparyMenuCnt(xCount)
					
					if CStr(Request("hidBunruiSentaku")) = "4" then '分類：全て（閲覧ﾓｰﾄﾞ）
			%>			
					<!--メニューごとにしか表示がない部分↓-->
					<td height="22px" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan=<%=aparyMenuCnt(xCount)%>>
						<input type="checkbox" name="chkTMenuOff" rowspan=<%=aparyMenuCnt(xCount)%> value="<%=agstrGetData(0,xIdx)%>" <%=xCheck%>
							onclick="javascript:if(this.checked){this.value=1}else{this.value=0}" disabled>
					</td>
					<td height="22px" align="left" valign="top" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan=<%=aparyMenuCnt(xCount)%>>
						&nbsp;<%=agstrGetData(2,xIdx)%>
					</td>
					<td height="22px" align="left" valign="top" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan=<%=aparyMenuCnt(xCount)%>>
						&nbsp;<%=agstrGetData(3,xIdx)%>
						<input type="hidden" name="txtKMenuNm" value="<%=agstrGetData(3,xIdx)%>">
					</td>
					<!--メニューごとにしか表示がない部分↑-->
			<%
					else
			%>			
					<!--メニューごとにしか表示がない部分↓-->
					<td height="22px" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan=<%=aparyMenuCnt(xCount)%>>
						<input type="checkbox" name="chkTMenuOff" rowspan=<%=aparyMenuCnt(xCount)%> value="<%=agstrGetData(0,xIdx)%>" <%=xCheck%>
							onclick="javascript:if(this.checked){this.value=1}else{this.value=0}">
					</td>
					<td height="22px" align="left" valign="top" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan=<%=aparyMenuCnt(xCount)%>>
						<a href='javascript:afKMenuNmSet("<%=agstrGetData(2,xIdx)%>",<%=xCount%>);'>&nbsp;<%=agstrGetData(2,xIdx)%></a>
					</td>
					<td height="22px" align="left" valign="top" bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan=<%=aparyMenuCnt(xCount)%>>
						<input type="text" name="txtKMenuNm" style="WIDTH: 300px" maxlength=50 value="<%=agstrGetData(3,xIdx)%>">
					</td>
					<!--メニューごとにしか表示がない部分↑-->
			<%
					end if
			
					xCount = xCount + 1
					
				end if
				xKeyCount = xKeyCount - 1
			%>
					<td height="22px" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=agstrGetData(5,xIdx)%>
					</td>						
					<td height="22px" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
						&nbsp<%=agstrGetData(7,xIdx)%>
					</td>
					<td height="22px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<% if CStr(Request("hidBunruiSentaku")) = "4" then '分類：全て（閲覧ﾓｰﾄﾞ）%>
						&nbsp;<%=agstrGetData(8,xIdx)%>
					<% else %>
						<a href='javascript:afKKakakuSet("<%=agstrGetData(8,xIdx)%>",<%=xIdx%>);'>&nbsp;<%=agstrGetData(8,xIdx)%></a>
					<% end if %>
						<input type="hidden" name="hidTujoKakaku" value="<%=agstrGetData(8,xIdx)%>">
					</td>
					<% if IsNull(agstrGetData(9,xIdx)) then
					      apStrKyanpenKakaku = ""
					   else
						  apStrKyanpenKakaku = agstrGetData(9,xIdx)
					   end if
					   
					   if CStr(Request("hidBunruiSentaku")) = "4" then '分類：全て（閲覧ﾓｰﾄﾞ）
					%>
					<td height="22px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%=apStrKyanpenKakaku%>
						<input type="hidden" name="txtKyanpenKakaku" value="<%=apStrKyanpenKakaku%>">
					</td>
					<%
						else
					%>
					<td height="22px" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtKyanpenKakaku" style="WIDTH: 80px;text-align:right;" align="right" value="<%=apStrKyanpenKakaku%>">
					</td>
					<%
						end if
					%>
						<input type="hidden" name="hidMenuCd" value="<%=agstrGetData(1,xIdx)%>">
						<input type="hidden" name="hidMenuNm" value="<%=agstrGetData(2,xIdx)%>">
						<input type="hidden" name="hidHansokuKbn" value="<%=agstrGetData(10,xIdx)%>">
						<input type="hidden" name="hidSetteiCd1" value="<%=agstrGetData(4,xIdx)%>">
						<input type="hidden" name="hidSetteiCd2" value="<%=agstrGetData(6,xIdx)%>">
						<input type="hidden" name="hidKMenuNm" value="<%=agstrGetData(3,xIdx)%>">
						<input type="hidden" name="hidTMenuOff" value="<%=agstrGetData(0,xIdx)%>">
			<% next	%>

			</table>
				<input type="hidden" name="hidKensakuHoukou">
				<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
				<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
				<input type="hidden" name="hidTirasiCd" value="<%=agintTirasiSikibetuCd%>">
				<input type="hidden" name="hidSetteiKbn" value="<%=agintSetteiTaisyo%>">
				<input type="hidden" name="selTaisyo" value="<%=agstrTaisyo%>">
				<input type="hidden" name="hidOldSetteiKbn" value="<%=agintSetteiTaisyo%>">
				<input type="hidden" name="hidOldSelTaisyo" value="<%=agstrTaisyo%>">
				<input type="hidden" name="selMenuGrpList" value="<%=agstrMenuGrp%>">
				<input type="hidden" name="selMenuBmnList" value="<%=agstrMenuBmn%>">
				<input type="hidden" name="rdoSettei" value="<%=agintSettei%>">
				<input type="hidden" name="txtMenuCdFrom" value="<%=aglngMenuCdFrom%>">
				<input type="hidden" name="txtMenuCdTo" value="<%=aglngMenuCdTo%>">
				<input type="hidden" name="hidHyojiGamenKbn" value="<%=agintHyojiGamenKbn%>">
				<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
				<input type="hidden" name="hidSetteiTaisyo" value="<%=request("hidSetteiTaisyo")%>">
				<input type="hidden" name="hidTaisyoCd" value="<%=agstrTaisyo%>">
				<input type="hidden" name="hidKyanpenKakaku" value="<%=request("txtKyanpenKakaku")%>">
				<input type="hidden" name="hidPopSentakuBasyo" value="<%=request("hidPopSentakuBasyo")%>">
				<input type="hidden" name="hidSeniPhase" value="<% = request("hidSeniPhase")%>">
				<input type="hidden" name="hidFukusuKakaku" value="<%=agintFukusuKakaku%>">
				<input type="hidden" name="txtMenuNm" value="<%=request("txtMenuNm")%>">
				<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
				<input type="hidden" name="hidPushFlg" value="<%=request("hidPushFlg")%>">
				<input type="hidden" name="hidTirasiTaisyoKbn" value="<%=request("hidTirasiTaisyoKbn")%>">
				<input type="hidden" name="hidBunrui" value="<%=request("hidBunrui")%>">
				<input type="hidden" name="hidMenuCntArray" value="<%=apstrMenuCnt%>">
				<input type="hidden" name="hidDispCnt" value="<%=Ubound(agstrGetData,2)%>">
				<input type="hidden" name="hidDispMenuCnt" value="<%=xCount%>">
				<input type="hidden" name="hidBunruiSentaku" value="<%=Request("hidBunruiSentaku")%>">
				<input type="hidden" name="hidSelectKensuIndex" value=<%= agintPage - 1%>>
				
<script Language="JavaScript">
<!--

	parent.fraList.frmSearch.hidOldSetteiKbn.value=<%=agintSetteiTaisyo%>
	parent.fraList.frmSearch.hidOldselTaisyo.value='<%=agstrTaisyo%>'
	

function MovePage(xNum)
{
	frmMeisai.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum -2);
	frmMeisai.submit();
}
	afshiborikomiEndBtn();
	

	
//-->
</script>
			</form></td></tr>
		</table>
	</body>
</html>


<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd,apintMsgCd2)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成 by 田村
'************************************************************************
Dim apstrMsg
Dim apstrMsg2

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "識別番号 = " & aglngSikibetuCd & "番は、他のユーザにより"
	case 8
		apstrMsg = "業態マスタに必要なデータがありませんでした"
	case 9
		apstrMsg = "店舗マスタに必要なデータがありませんでした"
	case 10
		apstrMsg = "業態マスタまたは店舗マスタに必要なデータがありませんでした"
	case 11
		apstrMsg = "検索データがありませんでした"
	case 12
		apstrMsg = "ユーザによりデータが削除されています"
	case 13
		apstrMsg = "対象となる店舗がありません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	select case apintMsgCd2
	case 0
		apstrMsg2 =""
	case 4
		apstrMsg2 ="識別番号 = " & agstrSaisin & "番"
	case 7
		apstrMsg2 ="データが削除されています"
	case 8
		apstrMsg2 ="検索をやり直してください"		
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
				<font color="red"><strong><%=apstrMsg%><br><br><%=apstrMsg2%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>

<script Language="JavaScript">
<!--	
	afSyokiBtn();

-->
</script>
	<% 

End sub
%>

<%
function afUpdateWork()
'************************************************************************
'*  関数名　　: function afUpdateWork() 
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀｱｯﾌﾟﾃﾞｰﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 7.11.7   新規作成  by 田村
'*            : Rev 8.6.9    明細1件のとき削除されないバグ修正 by 大庭
'*            : Rev 9.7.2    ポケットフーズ2次フェーズ対応 by M.Iiduka
'*            : Rev 16.5.18  価格0円登録可能対応 by tamura
'************************************************************************
Dim xStr
Dim apintKyanpenKakaku
Dim apintMenuCd
Dim apintMenuNm
Dim apintTujoKakaku
Dim xIdx
Dim xCnt
Dim apintPopSentakuBasyo
Dim apstrMeisaiSentakuBasyo
Dim apintTMenuOff
Dim apintHansokuKbn
Dim apintSetteiCd1
Dim apintSetteiCd2
Dim apstrKyanpenMenuMn
Dim xLoop

	'HTML作成
	afUpdateWork=false
	
	on error resume next
	
	if CStr(request("hidDispCnt")) ="0" then
		xLoop = 0
	else
		apintKyanpenKakaku=split(request("txtKyanpenKakaku"),",")        'ｷｬﾝﾍﾟｰﾝ価格
		apintMenuCd=split(request("hidMenuCd"),",")                      'ﾒﾆｭｰCD
		apintTMenuOff=split(request("hidTMenuOff"),",")                  '通常ﾒﾆｭｰOFF
		apintHansokuKbn=split(request("hidHansokuKbn"),",")              '販促区分
		apintSetteiCd1=split(request("hidSetteiCd1"),",")                '設定CD1
		apintSetteiCd2=split(request("hidSetteiCd2"),",")                '設定CD2
		apstrKyanpenMenuMn=split(request("hidKMenuNm"),",")              'ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称
		xLoop = Ubound(apintKyanpenKakaku)
	end if

	for xIdx=0 to xLoop

		'ｷｬﾝﾍﾟｰﾝ価格の更新
		xStr = "update WM_ｷｬﾝﾍﾟｰﾝ set "
		if xLoop = 0 then
			if Trim(request("txtKyanpenKakaku"))<>"" then
				xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格=" & clng(request("txtKyanpenKakaku"))
			else			
				xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格 = null "
			end if
			xStr = xStr & " where SESSIONID='" & agstrSessionID & "'"
			xStr = xStr & " and 作成日時='" & agstrDateTime & "'"
			xStr = xStr & " and 企業CD =" & aglngKigyoCd
			if agintHyojiGamenKbn = 0 then		'業態or店舗選択画面
				'業態
				if agintSetteiTaisyo = 0 then
					xStr = xStr & " and 業態CD = " & agstrTaisyo
					xStr = xStr & " and 店舗CD = 0 "
				'店舗
				else 
					xStr = xStr & " and 店舗CD = " & agstrTaisyo
					xStr = xStr & " and 業態CD = 0 "
				end if
			end if
			xStr = xStr & " and ﾒﾆｭｰCD=" & request("hidMenuCd")
			xStr = xStr & " and 販促区分=" & request("hidHansokuKbn")
			xStr = xStr & " and 設定CD1=" & request("hidSetteiCd1")
			xStr = xStr & " and 設定CD2=" & request("hidSetteiCd2")
		else
			if Trim(apintKyanpenKakaku(xIdx))<>"" then
				xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格=" & clng(apintKyanpenKakaku(xIdx))
			else			
				xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格 = null "
			end if
			xStr = xStr & " where SESSIONID='" & agstrSessionID & "'"
			xStr = xStr & " and 作成日時='" & agstrDateTime & "'"
			xStr = xStr & " and 企業CD =" & aglngKigyoCd
			if agintHyojiGamenKbn = 0 then		'業態or店舗選択画面
				'業態
				if agintSetteiTaisyo = 0 then
					xStr = xStr & " and 業態CD = " & agstrTaisyo
					xStr = xStr & " and 店舗CD = 0 "
				'店舗
				else 
					xStr = xStr & " and 店舗CD = " & agstrTaisyo
					xStr = xStr & " and 業態CD = 0 "
				end if
			end if
			xStr = xStr & " and ﾒﾆｭｰCD='" & apintMenuCd(xIdx) & "'"
			xStr = xStr & " and 販促区分=" & apintHansokuKbn(xIdx) 
			xStr = xStr & " and 設定CD1=" & apintSetteiCd1(xIdx)
			xStr = xStr & " and 設定CD2=" & apintSetteiCd2(xIdx)
		end if

		objConn.execute xStr,xCnt
											
		if err<>0 then
			call csClsPGSTATUS
			Call csOutputLogTxt(Err.Number,"afUpdateWork(poptenpo.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			call asDisplayMsg(99,0)
			exit function
		end if
		
		'ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称,通常ﾒﾆｭｰ表示区分の更新
		xStr = "update WM_ｷｬﾝﾍﾟｰﾝ set "
		if xLoop = 0 then
			xStr = xStr & " 通常ﾒﾆｭｰ表示区分 = " & request("hidTMenuOff")
			xStr = xStr & ",ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 = '" & request("hidKMenuNm")  & "'"
			xStr = xStr & " where SESSIONID='" & agstrSessionID & "'"
			xStr = xStr & " and 作成日時='" & agstrDateTime & "'"
			xStr = xStr & " and 企業CD =" & aglngKigyoCd
			if agintHyojiGamenKbn = 0 then		'業態or店舗選択画面
				'業態
				if agintSetteiTaisyo = 0 then
					xStr = xStr & " and 業態CD = " & agstrTaisyo
					xStr = xStr & " and 店舗CD = 0 "
				'店舗
				else 
					xStr = xStr & " and 店舗CD = " & agstrTaisyo
					xStr = xStr & " and 業態CD = 0 "
				end if
			end if
			xStr = xStr & " and ﾒﾆｭｰCD=" & request("hidMenuCd")
			xStr = xStr & " and 販促区分=" & request("hidHansokuKbn")
		else
			xStr = xStr & " 通常ﾒﾆｭｰ表示区分 = " & apintTMenuOff(xIdx)
			xStr = xStr & ",ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 = '" & Trim(apstrKyanpenMenuMn(xIdx)) & "'"
			xStr = xStr & " where SESSIONID='" & agstrSessionID & "'"
			xStr = xStr & " and 作成日時='" & agstrDateTime & "'"
			xStr = xStr & " and 企業CD =" & aglngKigyoCd
			if agintHyojiGamenKbn = 0 then		'業態or店舗選択画面
				'業態
				if agintSetteiTaisyo = 0 then
					xStr = xStr & " and 業態CD = " & agstrTaisyo
					xStr = xStr & " and 店舗CD = 0 "
				'店舗
				else 
					xStr = xStr & " and 店舗CD = " & agstrTaisyo
					xStr = xStr & " and 業態CD = 0 "
				end if
			end if
			xStr = xStr & " and ﾒﾆｭｰCD='" & apintMenuCd(xIdx) & "'"
			xStr = xStr & " and 販促区分=" & apintHansokuKbn(xIdx) 
		end if

		objConn.execute xStr,xCnt
											
		if err<>0 then
			call csClsPGSTATUS
			Call csOutputLogTxt(Err.Number,"afUpdateWork(poptenpo.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			call asDisplayMsg(99,0)
			exit function
		end if
		
	next		
	
	if agintSeniPhase<>0 and agintPhase=2 then
		call csSetPGSTATUS_Bar(10)		
		call csSetPGSTATUS_F()
		call csClsPGSTATUS
	end if
		
	afUpdateWork=true
	
end function
%>
<%
function afUpdateWorkFlg()
'************************************************************************
'*  関数名　　: function afUpdateWorkFlg() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀｱｯﾌﾟﾃﾞｰﾄ(ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim xStr
Dim xCnt

	'HTML作成
	afUpdateWorkFlg=false
	
	on error resume next
	
	'ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格の更新(ｷｬﾝﾍﾟｰﾝ価格設定があるものは"1")
	xStr = "update WM_ｷｬﾝﾍﾟｰﾝ set "
	xStr = xStr & " ｻﾌﾞｷｬﾝﾍﾟｰﾝ価格 = ｷｬﾝﾍﾟｰﾝ価格 "
	xStr = xStr & " where SESSIONID='" & agstrSessionID & "'"
	xStr = xStr & " and 作成日時='" & agstrDateTime & "'"
	xStr = xStr & " and 企業CD =" & aglngKigyoCd
	'xStr = xStr & " and ｷｬﾝﾍﾟｰﾝ価格 is not null "

	objConn.execute xStr,xCnt
											
	if err<>0 then
		call csClsPGSTATUS
		Call csOutputLogTxt(Err.Number,"afUpdateWorkFlg(poptenpo.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
		call asDisplayMsg(99,0)
		exit function
	end if
		
	afUpdateWorkFlg=true
	
end function
%>
<%
function afInsertData()
'************************************************************************
'*  関数名　　: function afInsertData() 
'*  版数　　　: 001
'*  機能概要　: M_ｷｬﾝﾍﾟｰﾝへﾃﾞｰﾀ挿入
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ｷｬﾝﾍﾟｰﾝ商品設定より遷移時使用
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　: 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim xStr
Dim xCnt
Dim agstrTaisyoSQL

	afInsertData=false
	
	on error resume next
	
	objConn.BeginTrans
	
	'WKﾃﾞｰﾀ分削除
	xStr = "delete from M_ｷｬﾝﾍﾟｰﾝ "
	xStr = xStr & " where exists ( select  * from WM_ｷｬﾝﾍﾟｰﾝ "
	xStr = xStr & " where WM_ｷｬﾝﾍﾟｰﾝ.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.業態CD=M_ｷｬﾝﾍﾟｰﾝ.業態CD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.店舗CD=M_ｷｬﾝﾍﾟｰﾝ.店舗CD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.販促区分=M_ｷｬﾝﾍﾟｰﾝ.販促区分 "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号 "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD=M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.設定CD1=M_ｷｬﾝﾍﾟｰﾝ.設定CD1 "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.設定CD2=M_ｷｬﾝﾍﾟｰﾝ.設定CD2 "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.SESSIONID=" & agstrSessionID
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.作成日時='" & agstrDateTime & "') "

	objConn.execute xStr,xCnt
					
	if err<>0 then
		call csClsPGSTATUS
		call csOutputLogTxt(Err.Number,"afInsertData(popmeisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		exit function
	else
		call csInsLog(1,xStr,xCnt,Err.number,Err.description,False)
	end if		
	
	'WKﾃﾞｰﾀ挿入
	xStr = "insert into M_ｷｬﾝﾍﾟｰﾝ ("
	xStr = xStr & "企業CD " 
	xStr = xStr & ",業態CD "
	xStr = xStr & ",店舗CD "
	xStr = xStr & ",ﾁﾗｼ識別番号 "
	xStr = xStr & ",販促区分 "
	xStr = xStr & ",ﾒﾆｭｰCD "
	xStr = xStr & ",ﾒﾆｭｰ名称 "
	xStr = xStr & ",設定CD1 "
	xStr = xStr & ",設定CD2 "
	xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
	xStr = xStr & ",通常ﾒﾆｭｰ表示区分 "
	xStr = xStr & ",ﾕｰｻﾞID "
	xStr = xStr & ",更新日付) "
	xStr = xStr & " select "
	xStr = xStr & " 企業CD " 
	xStr = xStr & ",業態CD "
	xStr = xStr & ",店舗CD "
	xStr = xStr & ",ﾁﾗｼ識別番号 "
	xStr = xStr & ",販促区分 "
	xStr = xStr & ",ﾒﾆｭｰCD "
	xStr = xStr & ",ｷｬﾝﾍﾟｰﾝﾒﾆｭｰ名称 "
	xStr = xStr & ",設定CD1 "
	xStr = xStr & ",設定CD2 "
	xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
	xStr = xStr & ",通常ﾒﾆｭｰ表示区分 "
	xStr = xStr & ",'" & agstrUserID & "'"
	xStr = xStr & ",'" & cfSetDatetime & "'"
	xStr = xStr & " from WM_ｷｬﾝﾍﾟｰﾝ "
	xStr = xStr & " where SESSIONID='" & agstrSessionID & "'"
	xStr = xStr & " and 作成日時='" & agstrDateTime & "'"
	xStr = xStr & " and ｷｬﾝﾍﾟｰﾝ価格 is not null"

	objConn.execute xStr,xCnt
					
	if err<>0 then
		call csClsPGSTATUS
		call csOutputLogTxt(Err.Number,"afInsertData(popmeisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
		objConn.RollbackTrans
		call asDisplayMsg(99,0)
		exit function
	else
		call csInsLog(1,xStr,xCnt,Err.number,Err.description,False)
	end if		

    objConn.CommitTrans	


%>
<script Language="JavaScript">
<!--
	parent.fraList.frmSearch.hidPhase.value=0
	afSyokiBtn();

//-->
</script>
<%

	call csSetPGSTATUS_Bar(10)		
	call csSetPGSTATUS_F()
	call csClsPGSTATUS
			
	call asDisplayMsg(6,0)

	afInsertData=true
	
end function
%>
<%
function afGetFukusyaTenpo()
'************************************************************************
'*  関数名　　: function afGetFukusyaTenpo() 
'*  版数　　　: 001
'*  機能概要　: 複写先店舗抽出
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
Dim xStr
Dim xCnt

	afGetFukusyaTenpo=false

	xStr = "select M_店舗.店舗CD,店舗名称 "
	xStr = xStr & " from M_店舗 "
	if cint(agintSetteiTaisyo)=0 then
		xStr = xStr & " left join M_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " on M_店舗.企業CD=M_ｷｬﾝﾍﾟｰﾝ.企業CD "
		xStr = xStr & " and M_店舗.業態CD=M_ｷｬﾝﾍﾟｰﾝ.業態CD "
		xStr = xStr & " where M_ｷｬﾝﾍﾟｰﾝ.企業CD=" & aglngKigyoCd
		xStr = xStr & " and M_ｷｬﾝﾍﾟｰﾝ.業態CD in (" & agstrTaisyo & ") "
		xStr = xStr & " and 店舗区分=0 "
		xStr = xStr & " and M_店舗.店舗CD  not in "
		xStr = xStr & " (select M_ｷｬﾝﾍﾟｰﾝ.店舗CD from M_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " where M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=" & agintTirasiSikibetuCd
		xStr = xStr & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD<>0 "
		xStr = xStr & " group by M_ｷｬﾝﾍﾟｰﾝ.店舗CD) "
		xStr = xStr & " group by M_店舗.店舗CD,店舗名称 "
	else
		xStr = xStr & " where M_店舗.企業CD=" & aglngKigyoCd
		xStr = xStr & " and 業態CD in ("
		xStr = xStr & " select M_店舗.業態CD from M_店舗 "
		xStr = xStr & " where M_店舗.企業CD=" & aglngKigyoCd
		xStr = xStr & " and 店舗CD in (" & agstrTaisyo & ")) "
		xStr = xStr & " and 店舗区分=0 "
		xStr = xStr & " and M_店舗.店舗CD not in ("
		xStr = xStr & " select 店舗CD from M_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " where M_ｷｬﾝﾍﾟｰﾝ.ﾁﾗｼ識別番号=" & agintTirasiSikibetuCd
		xStr = xStr & " and  M_ｷｬﾝﾍﾟｰﾝ.店舗CD<>0 "
		xStr = xStr & " group by M_ｷｬﾝﾍﾟｰﾝ.店舗CD) "
	end if
	
	agintTenpoResultFlg=cfMkArraySearchData(xStr,aglngTotalTenpoCnt,agstrGetTenpoData,false)

	select case agintTenpoResultFlg
		case SQL_DATA_NONE
		'データ無し処理
			call csClsPGSTATUS
			call asDisplayMsg(13,0)
			exit function
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call csClsPGSTATUS
			call asDisplayMsg(12,7)
			exit function
		case SQL_NG
		'エラー時の処理
			call csClsPGSTATUS
			call csOutputLogTxt(Err.Number,"afGetFukusyaTenpo(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			call asDisplayMsg(99,0)
			exit function
	end select	
			
	call csSetPGSTATUS_Bar(15)		
	call csSetPGSTATUS_F()
	call csClsPGSTATUS

	afGetFukusyaTenpo=true
	
end function

Sub asSelTenpo()
'************************************************************************
'*  関数名　　: Sub asSelTenpo() 
'*  版数　　　: 001
'*  機能概要　: 複写用ｾﾚｸﾄﾎﾞｯｸｽHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
Dim xIdx

%>
	<table WIDTH="400px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="30px"><td>
		</td></tr>
		<tr><td >
		<form action="popmeisai.asp" method="post" name="frmFukusya" target="_self" onsubmit="return false">
			<table WIDTH="100%"  ALIGN="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr ALIGN="center">
					<td width="100px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">複写対象店舗</font>
					</td>
					<td  width="300px"NOWRAP align="center" height="68px"  >
						<select size="1"  name="selFukusyaTenpoList" style="width:100%; height:100%;"size="4" multiple >
						<% for xIdx=0 to aglngTotalTenpoCnt-1	%>
							<option  value="<%=agstrGetTenpoData(0,xIdx)%>"><%=agstrGetTenpoData(1,xIdx)%></option>
						<% next	%>
						</select>
					</td>
				</tr>
			<input type="hidden" name="hidPhase" value="4">
			<input type="hidden" name="hidTirasiCd" value="<%=agintTirasiSikibetuCd%>">
			<input type="hidden" name="selTaisyo" value="<%=agstrTaisyo%>">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
			<input type="hidden" name="hidSetteiTaisyo" value="<%=request("hidSetteiTaisyo")%>">
			<input type="hidden" name="hidTaisyoCd" value="<%=request("hidTaisyoCd")%>">
			<input type="hidden" name="hidTaisyoNm" value="<%=request("hidTaisyoNm")%>">
			<input type="hidden" name="hidSeniPhase" value="<% = request("hidSeniPhase")%>">
			<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
			<input type="hidden" name="hidPushFlg" value="<%=request("hidPushFlg")%>">
			<input type="hidden" name="hidTirasiTaisyoKbn" value="<%=request("hidTirasiTaisyoKbn")%>">
			</table>
		</form></td></tr>
	</table>
<script Language="JavaScript">
<!--
	parent.fraCommand.shiborikomiimg.disabled=false
	parent.fraCommand.document.shiborikomiimg.src="../../images/shiborikomi.gif";
	parent.fraCommand.koushinimg.disabled=false
	parent.fraCommand.document.koushinimg.src="../../images/koushin.gif";



//-->
</script>
	</body>
	</html>
<%

end sub

%>
<%
function afFukusyaData()
'************************************************************************
'*  関数名　　: function afFukusyaData() 
'*  版数　　　: 001
'*  機能概要　: M_ｷｬﾝﾍﾟｰﾝへ複写ﾃﾞｰﾀ挿入
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
Dim xStr
Dim xCnt
Dim xIdx


	afFukusyaData=false
	
	on error resume next

	agstrTaisyoCd=split(request("selFukusyaTenpoList"),",")

	Redim agstrFukusyaKensu(Ubound(agstrTaisyoCd))
	
	for xIdx=0 to Ubound(agstrTaisyoCd)
		xStr = "insert into M_ｷｬﾝﾍﾟｰﾝ ("
		xStr = xStr & "企業CD " 
		xStr = xStr & ",業態CD "
		xStr = xStr & ",店舗CD "
		xStr = xStr & ",ﾁﾗｼ識別番号 "
		xStr = xStr & ",ﾒﾆｭｰCD "
		xStr = xStr & ",設定CD1 "
		xStr = xStr & ",設定CD2 "
		xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & ",ﾕｰｻﾞID "
		xStr = xStr & ",更新日付) "
		xStr = xStr & " select " & aglngKigyoCd
		xStr = xStr & ",0 "
		xStr = xStr & "," & Trim(agstrTaisyoCd(xIdx))
		xStr = xStr & "," & clng(agintTirasiSikibetuCd)		
		xStr = xStr & ",M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD " 
		xStr = xStr & ",設定CD1 "
		xStr = xStr & ",設定CD2 "
		xStr = xStr & ",ｷｬﾝﾍﾟｰﾝ価格 "
		xStr = xStr & ",'" & agstrUserID & "'"
		xStr = xStr & ",'" & cfSetDatetime & "'"
		xStr = xStr & " from M_ｷｬﾝﾍﾟｰﾝ "
		xStr = xStr & " inner join ( "
		xStr = xStr & " select M_ﾒﾆｭｰ詳細.企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ部門CD from M_ﾒﾆｭｰ詳細 "
		xStr = xStr & " inner join M_店舗 "
		xStr = xStr & " on M_ﾒﾆｭｰ詳細.企業CD=M_店舗.企業CD "
		xStr = xStr & " where M_ﾒﾆｭｰ詳細.企業CD=" & aglngKigyoCd
		xStr = xStr & " and 店舗CD=" & Trim(agstrTaisyoCd(xIdx))
		xStr = xStr & " and  ﾒﾆｭｰCD not in (select ﾒﾆｭｰCD from M_店舗未使用ﾒﾆｭｰ where 企業CD=" & aglngKigyoCd
		xStr = xStr & " and 店舗CD=" & Trim(agstrTaisyoCd(xIdx))
		xStr = xStr & " and M_店舗未使用ﾒﾆｭｰ.企業CD=M_店舗.企業CD "
		xStr = xStr & " and M_店舗未使用ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD) "
		xStr = xStr & " group by M_ﾒﾆｭｰ詳細.企業CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ部門CD) as M_ﾒﾆｭｰ詳細 "
		xStr = xStr & " on M_ｷｬﾝﾍﾟｰﾝ.企業CD=M_ﾒﾆｭｰ詳細.企業CD "
		xStr = xStr & " and M_ｷｬﾝﾍﾟｰﾝ.ﾒﾆｭｰCD=M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD "		
		xStr = xStr & " where M_ｷｬﾝﾍﾟｰﾝ.企業CD=" & aglngKigyoCd
		if cstr(request("hidSetteiTaisyo")) = "0" then
			xStr = xStr & " and M_ｷｬﾝﾍﾟｰﾝ.業態CD=" & Trim(agstrTaisyo)
		else
			xStr = xStr & " and M_ｷｬﾝﾍﾟｰﾝ.店舗CD=" & Trim(agstrTaisyo)
		end if
		xStr = xStr & " and ﾁﾗｼ識別番号=" & clng(agintTirasiSikibetuCd)

		objConn.execute xStr,xCnt	
	
		if err<>0 then
			call csClsPGSTATUS
			Call csOutputLogTxt(Err.Number,"asSelTenpo(popmeisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			call asDisplayMsg(99,0)
			exit function
		else
			agstrFukusyaKensu(xIdx)=xCnt
			Call csInsLog(1,xStr,xCnt,Err.number,Err.description,False)
		end if		
	next
	
	call csSetPGSTATUS_Bar(15)		
	call csSetPGSTATUS_F()
	call csClsPGSTATUS

	call asFukusyaMsg
	
	afFukusyaData=true

%>
<script Language="JavaScript">
<!--

	afSyokiBtn();

//-->
</script>
<%
	
	
end function
%>

<script Language="JavaScript">
<!--
	//<M_ｷｬﾝﾍﾟｰﾝ登録時対象ﾃﾞｰﾀ削除用>
	
	function asSendDataHansoku(){
		<% if cint(agintSeniPhase)<>0 then	%>
		//先に親が消された時は下記部分を飛ばす
		if (parent.opener.parent.fraMeisai!=undefined){
			frmMeisai.hidKyanpenTourokuFlg.value=1
			parent.opener.parent.fraMeisai.frmKyanpen.hidKyanpenTourokuFlg.value=1
			alert("ｷｬﾝﾍﾟｰﾝ登録内容は販促ﾁﾗｼ登録時に登録されます")
			parent.opener.parent.fraMeisai.frmKyanpen.Kyanpenbtn.disabled=false
		}
		<% end if	%>
	}
//-->
</script>

<%
sub asClose()
'************************************************************************
'*  関数名　　: sub asClose() 
'*  版数　　　: 001
'*  機能概要　: 閉じる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
%>
<script Language="JavaScript">
<!--
	parent.opener.asWinClose();
//-->
</script>

<%
end sub
%>

<%
Sub asFukusyaMsg
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成 by 田村
'************************************************************************
Dim xIdx


	agstrTaisyoNm=split(request("hidTaisyoNm"),",")
	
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
					<font color="red"><strong>複写登録が終了しました<br><br></strong></font>
				<% for xIdx=1 to Ubound(agstrTaisyoNm)	%>
					<font color="red"><strong><%=Trim(agstrTaisyoNm(xIdx))%>：<%=Trim(agstrFukusyaKensu(xIdx-1))%>件</strong></font><br>
				<% next	%>
				</center></td></tr>
		</table>
	</body>
	
	</html>

<script Language="JavaScript">
<!--	
	afSyokiBtn();

-->
</script>
	<% 

End sub
%>