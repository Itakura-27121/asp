<!-- js_geolocation.asp -->
<%
'************************************************************************
'*	ファイル名　: js_geolocation.asp
'*  機能概要　　: 経度・緯度計算処理のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Geolocation()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Geolocation()
'*  機能概要　: 経度・緯度計算処理のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

var apdblEarthRadius  = 6378.137 * Math.pow(10,3);	//地球の半径[単位:ｍ]
var apdblRadian       = 2 * Math.PI / 360;			//度からラジアンに変換する値  式:ラジアン = 角度 * apdblRadian

//var apdblLatDegreeLength = (2 * Math.PI * apdblEarthRadius) / 360;	//緯度1度分の距離[単位:ｍ]
//var apdblLngDegreeLength;											//経度1度分の距離[単位:ｍ]←関数内で値を計算する

//2点間の位置から距離を取得※単位は[ｍ]
function asGetGeolocationSpan(vLat1, vLng1, vLat2, vLng2){

var jLatSpan = Math.abs(vLat1 - vLat2);	//緯度の差
var jLngSpan = Math.abs(vLng1 - vLng2);	//経度の差
var jLatAverage = (vLat1 + vLat2) / 2;	//緯度の平均値

var jLength;	//求める距離

/*
	//経度1度分の距離を求める
	apdblLngDegreeLength = apdblLatDegreeLength * Math.cos(jLatAverage * 2 * Math.PI / 360);

	//三平方の定理より
	// jLength^2 = (vLat1-vLat2)^2 + (vLng1-vLng2)^2　として求める
	jLength = Math.sqrt( Math.pow((apdblLatDegreeLength * jLatSpan),2) + Math.pow((apdblLngDegreeLength * jLngSpan),2) );
*/

//別バージョン
	jLength = Math.acos( Math.sin(vLat1 * apdblRadian) * Math.sin(vLat2 * apdblRadian) + Math.cos(vLat1 * apdblRadian) * Math.cos(vLat2 * apdblRadian) * Math.cos(jLngSpan * apdblRadian) )
	jLength = jLength * apdblEarthRadius;

	return jLength;
}



//-->
</script>
<%
End Sub
%>