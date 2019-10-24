<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouen_detail_tenpo_kotuhi_Ajax -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->     	                    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tbf010/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: ouen_detail_tenpo_kotuhi_Ajax.asp
'*	機能概要		: 応援入力：応援設定画面の交通費情報取得及び設定
'*	備考			:
'*  更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim apintFcMode			    'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim aplngKigyoCd		    '企業CD
Dim apstrNengappi		    '年月日
Dim aplngShainCd		    '社員CD
Dim aplngMotoTenpoCd	    '応援元店舗CD
Dim aplngSakiTenpoCd	    '応援先店舗CD
Dim apKotuhiListCnt		    '自店交通費リストデータ数
Dim apKotuhiListTbl()	    '自店交通費リストデータ
Dim apOuenKotuhiListCnt		'応援交通費リストデータ数
Dim apOuenKotuhiListTbl()	'応援交通費リストデータ
Dim apstrJitenKotuhiMstFlg  '自店交通費マスタ値取得フラグ
Dim xOuenKotuhi             '応援交通費
Dim xJitenKotuhi            '自店交通費
Dim xKotuhiSiharaimoto      '交通費支払元
Dim xIdx
Dim apShainDataTbl()        '所属情報取得
Dim apstrMotoTenpoCdPast    '現在応援元店舗CD
Dim apstrShainCdPast        '現在従業員CD
Dim apstrNengappiPast       '前回検索日付
Dim xKotsuhiKasankubun      '交通費加算区分

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If
	
	apintFcMode			= CLng(Right(Session("PROCID") ,1))

	'POSTされた値を取得
	aplngKigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	apstrNengappi		= Trim(CStr(Request("Nengappi")))
	aplngShainCd		= CLng(Trim(CStr(Request("ShainCd"))))
	aplngSakiTenpoCd	= CLng(Trim(CStr(Request("SakiTenpoCd"))))
    aplngMotoTenpoCd	= CLng(Trim(CStr(Request("MotoTenpoCd"))))
	apstrJitenKotuhiMstFlg = Trim(CStr(Request("JitenKotuhiMstFlg")))
	apstrMotoTenpoCdPast = Trim(CStr(Request("MotoTenpoCdPast")))
	apstrShainCdPast = Trim(CStr(Request("ShainCdPast")))
	apstrNengappiPast	= Trim(CStr(Request("HidNengappi")))
	
	'応援交通費、自店交通費データ取得
	If cfConnectDatabase Then
        '自店交通費取得
		If Not(afGetOuenNewData(apintFcMode, aplngKigyoCd, aplngShainCd, apstrNengappi, aplngMotoTenpoCd, apKotuhiListCnt, apKotuhiListTbl)) Then
			apstrMessage = MSG_ERR001
		End If
        '応援交通費、交通費支払元取得
		If Not(afGetOuenSakiTenpoList(aplngKigyoCd, apstrNengappi, aplngShainCd, apOuenKotuhiListCnt, apOuenKotuhiListTbl)) Then
			apstrMessage = MSG_ERR001
		End If
        '所属情報取得
	    If afGetShainData(aplngKigyoCd, aplngShainCd, apstrNengappi, apShainDataTbl) Then
    	    Response.Write "<input type=""hidden"" id=""hidSyainTenpoCdReget"" name=""hidSyainTenpoCdReget"" value=""" & apShainDataTbl(1, 0) & """>"
    	    Response.Write "<input type=""hidden"" id=""hidSyainBushoCdReget"" name=""hidSyainBushoCdReget"" value=""" & apShainDataTbl(2, 0) & """>"
	    End If
		Call cfCloseDatabase
	Else
		apstrMessage = MSG_ERR001
	End If

    If apKotuhiListCnt > 0 Then
        xJitenKotuhi = 0
        For xIdx = 0 To apKotuhiListCnt - 1
            '自店交通費をセット
            xJitenKotuhi = apKotuhiListTbl(3, xIdx)
            '所属店舗の交通費加算区分をセット
            If CStr(aplngMotoTenpoCd) = CStr(apKotuhiListTbl(7, xIdx)) Then
                xKotsuhiKasankubun = apKotuhiListTbl(6, xIdx)
            End If
        Next       
	    Response.Write "<input type=""hidden"" id=""hidJitenKotuhi"" name=""hidJitenKotuhi"" value=""" & xJitenKotuhi & """>"
	    Response.Write "<input type=""hidden"" id=""hidJitenKotuhiMst"" name=""hidJitenKotuhiMst"" value=""" & apKotuhiListTbl(4, 0) & """>"
	    Response.Write "<input type=""hidden"" id=""hidKotuhiKubun"" name=""hidKotuhiKubun"" value=""" & apKotuhiListTbl(5, 0) & """>"
	    Response.Write "<input type=""hidden"" id=""hidKotuhiKasanKubunReget"" name=""hidKotuhiKasanKubunReget"" value=""" & xKotsuhiKasankubun & """>"

    Else
	    Response.Write "<input type=""hidden"" id=""hidJitenKotuhi"" name=""hidJitenKotuhi"" value=""0"">"
    End If
    '応援交通費をセット
    If apOuenKotuhiListCnt > 0 Then
        xOuenKotuhi = 0
        For xIdx = 0 To apOuenKotuhiListCnt - 1
            '該当応援先店舗の応援交通費、交通費支払元を取得
           If Clng(apOuenKotuhiListTbl(4, xIdx)) = aplngSakiTenpoCd Then

                xOuenKotuhi = apOuenKotuhiListTbl(2, xIdx)
                xKotuhiSiharaimoto = apOuenKotuhiListTbl(3, xIdx)
            End If
        Next 
	    Response.Write "<input type=""hidden"" id=""hidOuenKotuhi"" name=""hidOuenKotuhi"" value=""" & xOuenKotuhi & """>"
	    Response.Write "<input type=""hidden"" id=""hidKotuhiSiharaimoto""  name=""hidKotuhiSiharaimoto"" value=""" & xKotuhiSiharaimoto & """>"
    Else
	    Response.Write "<input type=""hidden"" id=""hidOuenKotuhi"" name=""hidOuenKotuhi"" value=""0"">"
	    Response.Write "<input type=""hidden"" id=""hidKotuhiSiharaimoto"" name=""hidKotuhiSiharaimoto"" value=""0"">"
    End If

    '応援元店舗CD、従業員CD、年月日の履歴を保持
	Response.Write "<input type=""hidden"" id=""hidMotoTenpoCdPastReget"" nse=""hidMotoTenpoCdPastReget"" value=""" & aplngMotoTenpoCd & """>"
	Response.Write "<input type=""hidden"" id=""hidShainCdPastReget"" name=""hidShainCdPastReget"" value=""" & aplngShainCd & """>"
	Response.Write "<input type=""hidden"" id=""hidSubDatePastReget"" name=""hidSubDatePastReget"" value=""" & apstrNengappi & """>"

%>
