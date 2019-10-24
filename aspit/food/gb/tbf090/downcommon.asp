<%
Sub	asCsvDownLoad(apstrHeadder(),apstrData(),apstrFileNm,apFlg)
'************************************************************************
'*  関数名　　	: csDownLoad 
'*  版数　　　	: 001
'*  機能概要　	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ(csv)
'*  引数　　　	: apstrHeadder:ヘッダ情報(二次元配列)1行目_ﾍｯﾀﾞｰ名称,2行目_文字ﾀｲﾌﾟ(0:文字,1数値)
'*				:  apFlg:ヘッダ(true:有 false:無)
'*				: apstrData:ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(二次元配列)
'*				: apstrFileNm:ﾀﾞｳﾝﾛｰﾄﾞFile名
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrCsv    
Dim apintIdx_c
Dim apintIdx_r
	
    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 
	Response.AddHeader "Content-Disposition","filename=" & apstrFileNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"

	'ﾃﾞｰﾀｸﾘｱ
	apstrCsv = ""
	'ﾍｯﾀﾞｰｾｯﾄ
	if apFlg = True then
		for apintIdx_c = 0 to ubound(apstrHeadder,2)
			apstrCsv = apstrCsv & """" & apstrHeadder(0,apintIdx_c) & ""","
		next
		apstrCsv = apstrCsv & VbNewLine
	end if
	
	'ｶｳﾝﾀ初期化
	apintIdx_r = 0
    Do until apintIdx_r > ubound(apstrData,2)
		for apintIdx_c = 0 to ubound(apstrHeadder,2)
			'数値判断
			if cint(apstrHeadder(1,apintIdx_c))=0 then
				'文字列
				apstrCsv = apstrCsv & """" & apstrData(apintIdx_c,apintIdx_r) & ""","
			else
				'数値
				apstrCsv = apstrCsv & apstrData(apintIdx_c,apintIdx_r) & ","
			end if
        next
        apstrCsv = apstrCsv & VbNewLine
        apintIdx_r = apintIdx_r + 1
		Response.Write apstrCsv
		Response.flush
		apstrCsv = ""
    loop
    
	Response.end
end sub
%>