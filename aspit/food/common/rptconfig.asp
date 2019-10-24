<!-- Revision 9.12.1 rptConfig -->
<%
'**************************************************************
'ƒAƒNƒeƒBƒuƒŒƒ|[ƒg—p•Ï”éŒ¾   ŠÂ‹«‚É‚æ‚è•ÏX‚ ‚è
'**************************************************************
CONST AR2_COMMON = "ARep2r121"
CONST AR_GAR010 = "GAR010R151"		'”„ã“ú•ñ

'CONST AR_GAR020 = "GAR020R102"		'‰c‹Æ•ñ				2004/07/01 ”pŽ~
'CONST AR_GAR030 = "GAR030R110"		'ŽžŠÔ•Ê”„ã				2004/07/01 ”pŽ~
'CONST AR_GAR040 = "GAR040R102"		'ƒƒjƒ…[•”–å•Ê”„ã		2004/07/01 ”pŽ~
'CONST AR_GAR050 = "GAR050R121"		'”„ã•ñ‘				2004/08/06 ”pŽ~
'CONST AR_GAR150 = "GAR150R100"		'‹q‘w•Ê”„ã	            2007/12/14 ”pŽ~
'CONST AR_GAR160 = "GAR160R141"		'ABC•ªÍ					2004/07/09 ”pŽ~
'CONST AR_GAR170 = "GAR170R100"		'ABCD•ªÍ				2004/07/09 ”pŽ~
'CONST AR_GAR180 = "GAR180R100"		'—\ŽZŽÀÑ•\(“ú•Ê)	2009/09/01 ”pŽ~
CONST AR_GAR180 = "GAR180R101"		'—\ŽZŽÀÑ•\(“ú•Ê)	2009/09/01 ’Ç‰Á
CONST AR_GAR190 = "GAR190R110"		'—\ŽZŽÀÑ•\(T•Ê)
CONST AR_GAR200 = "GAR200R102"		'—\ŽZŽÀÑ•\(—j“ú•Ê)
'CONST AR_GAR210 = "GAR210R100"		'—\ŽZŽÀÑ•\(ŒŽ•Ê)       2007/12/14 ”pŽ~
CONST AR_GAR220 = "GAR220R131"		'“X•Ü‰Ò“®ó‹µ•\[FC‘Î‰žŠÜ]
CONST AR_GAR230 = "GAR230R100"		'—\ŽZŽÀÑ•\(“X•Ü•Ê)
'CONST AR_GAR240 = "GAR240R100"		'“X•Ü•Ê“úŽŸ—\ŽÀ•\       2007/12/14 ”pŽ~
CONST AR_GAR280 = "GAR280R221"		'“X•Ü•Ê“úŽŸ—\ŽÀ•\
'CONST AR_GAR310 = "GAR310R200"		'”Ì”„“ú•ñ               2007/12/14 ”pŽ~
CONST AR_GAR380 = "GAR380R110"		'ŽžŠÔ•Ê‚`‚a‚b•ªÍ
CONST AR_GAR420 = "GAR420R100"		'‹Æ–±“ú•ñ
'FC‘Î‰ž•ª
CONST AR_GAR440 = "GAR440R110"		'”„ã“ú•ñ(FC)
CONST AR_GAR450 = "GAR450R121"		'‰c‹Æ•ñ(FC)
CONST AR_GAR460 = "GAR460R121"		'ŽžŠÔ•Ê”„ã(FC)
CONST AR_GAR470 = "GAR470R120"		'ÒÆ­°•”–å•Ê”„ã(FC)
'CONST AR_GAR480 = "GAR480R121"		'”„ã•ñ‘(FC)         2007/12/14 ”pŽ~
'CONST AR_GAR490 = "GAR490R120"		'ABC•ªÍ(FC)            2007/12/14 ”pŽ~
CONST AR_GAR510 = "GAR510R100"		'ABCD•ªÍ(FC)

'CONST AR_GAR540 = "GAR540R500"		'”„ã“úŒv               2007/12/14 ”pŽ~

CONST AR_GBR020 = "GBR020R100"		'‹Î‘Óˆê——•\i“ú•Êj
CONST AR_GBR030 = "GBR030R100"		'‹Î‘Óˆê——•\i]‹Æˆõ•Êj
CONST AR_GBR040 = "GBR040R101"		'‹Î‘ÓWŒv•\i]‹Æˆõj
CONST AR_GBR100 = "GBR100R110"		'‹Î‘ÓWŒv•\i•”j

CONST AR_GCF020 = "GCF020R100"		'¿‹ˆê——
CONST AR_GCR040 = "GCR040R100"		'“ü‹àˆê——•\
CONST AR_GCR050 = "GCR050R100"		'”„Š|‹àŽc‚ˆê——
CONST AR_GCR060 = "GCR060R100"		'”„Š|Œ³’ 

'CONST AR_GER070 = "GER070R200"		'“ú•Ê¼ÌÄ•\
CONST AR_GER080 = "GER070R201"		'“ú•Ê¼ÌÄ•\
CONST AR_GER090 = "GER090R100"		'¼ÌÄ—\’èŽÀÑ•\
'CONST AR_GER100 = "GER100R120"		'ŒŽŠÔ¼ÌÄlŒ”ï—¦•\	2009/09/01 ”pŽ~
CONST AR_GER100 = "GER100R140"		'ŒŽŠÔ¼ÌÄlŒ”ï—¦•\	2009/09/01 ’Ç‰Á

'CONST AR_GFR020 = "GFR020R100"		'“úŽŸ‘¹‰v•\             2007/12/14 ”pŽ~
'CONST AR_GFR030 = "GFR030R100"		'“X•Ü•Ê“úŽŸ‘¹‰v•\       2007/12/14 ”pŽ~
'CONST AR_GFR050 = "GFR050R100"		'Œo”ïŽÀÑ•\		2009/09/01 ”pŽ~
CONST AR_GFR050 = "GFR050R110"		'Œo”ïŽÀÑ•\		2009/09/01 ’Ç‰Á		
CONST AR_GFR060 = "GFR060R100"		'‘¹‰vŒvŽZ‘i’PŒŽj
CONST AR_GFR070 = "GFR070R100"		'‘¹‰vŒvŽZ‘i12ƒ–ŒŽj
CONST AR_GFR080 = "GFR080R101"		'‘¹‰vŒvŽZ‘i“X•Ü•Êj
CONST AR_GFR090 = "GFR090R100"		'”„ã‘—˜‰v•ñ‘iT•Êj
CONST AR_GFR100 = "GFR100R100"		'”„ã‘—˜‰v•ñ‘i“X•ÜET•Êj

CONST AR_GGF140_1 = "GGF140_1R100"	'“üoŒÉˆê——
CONST AR_GGF140_2 = "GGF140_2R100"	'“üoŒÉ–¾×ˆê——
CONST AR_GGR040 = "GGR040R100"		'”[•i–¾×‘
CONST AR_GGR120 = "GGR120R100"		'”„ãoŒÉˆê——iÒÆ­°•Êj
CONST AR_GGR130 = "GGR130R100"		'”„ãoŒÉˆê——iHÞ•Êj
CONST AR_GGR170 = "GGR170R100"		'HÞƒƒXˆê——
CONST AR_GGR180 = "GGR180R101"		'HÞƒƒX•ªÍ•\
CONST AR_GGR190 = "GGR190R111"		'’I‰µ‹L“ü•\FFC”Å‹¤’Ê
CONST AR_GGR210 = "GGR210R110"		'’I‰µˆê——FFC”Å‹¤’Ê
CONST AR_GGR220 = "GGR220R110"		'’I‰µˆê——(•ª—Þ•Ê)FFC”Å‹¤’Ê
CONST AR_GGR240 = "GGR240R120"		'’I‰µWŒv•\

CONST AR_GHR060 = "GHR060R101"		'–{•”Žó’Æ‰ï

CONST AR_GIR110 = "GIR110R101"		'—\–ñó‹µ•\i“X•Ü•Êj
CONST AR_GIR120 = "GIR120R101"		'—\–ñó‹µ•\i•”‰®•Êj
CONST AR_GIR130 = "GIR130R101"		'—\–ñˆê——•\i•”‰®•Êj
CONST AR_GIR140 = "GIR140R101"		'—\–ñˆê——•\iŽžŠÔ•Êj
CONST AR_GIR150 = "GIR150R110"		'—\–ñó‹µ•\
CONST AR_GIR160 = "GIR160R100"		'—\–ñ—¿—ˆê——•\
CONST AR_GIR170 = "GIR170R100"		'—\–ñ—¿—WŒv•\
'CONST AR_GIR250 = "GIR250R110"		'ŒÚ‹q‘ä’                2007/12/14 ”pŽ~
CONST AR_GIR260 = "GIR260R101"		'DM

CONST AR_GJR030 = "GJR030R121"		'
'CONST AR_GJR080 = "GJR080R120"		'”[•i–¾×‘             2007/12/14 ”pŽ~
'CONST AR_GJR110 = "GJR110R131"		'ƒg[ƒ^ƒ‹ƒsƒbƒLƒ“ƒOƒŠƒXƒg 2007/12/14 ”pŽ~
'CONST AR_GJR140 = "GJR140R100"		'“X•ÊŽd•ªƒŠƒXƒg         2007/12/14 ”pŽ~

'CONST AR_GKR020 = "GKR020R110"		'Žx•¥—\’è•\             2007/12/14 ”pŽ~
CONST AR_GKR030 = "GKR030R100"		'”ƒŠ|‹àŽc‚ˆê——
'CONST AR_GKR040 = "GKR040R100"		'”ƒŠ|Œ³’                2007/12/14 ”pŽ~
'CONST AR_GKR090 = "GKR090R103"		'Žx•¥’Ê’m‘             2007/12/14 ”pŽ~
'CONST AR_GKR100 = "GKR100R100"		'“ü‹àŠm’è‘
CONST AR_GKR160 = "GKR160R110"		'”ƒŠ|Œ³’ (FC)
CONST AR_GKR200 = "GKR200R100"		'FC”ƒŠ|‹àŽc‚ˆê——

CONST AR_GMR270 = "GMR270R191"		'ƒI[ƒ_[ƒuƒbƒNˆóü

CONST AR_GSR070 = "GSR070R123"		'•ª—Þ•ÊŽd“üŽÀÑ•\
'CONST AR_GSR080 = "GSR080R120"		'Žd“üæ•Ê‡ˆÊ•\         2007/12/14 ”pŽ~
'CONST AR_GSR090 = "GSR090R131"		'HÞ•ÊŽd“ü•\(“X•Ü’PˆÊ) 2007/12/14 ”pŽ~
CONST AR_GSR100 = "GSR100R110"		'Žd“üæ•Ê„ˆÚ•\
CONST AR_GSR110 = "GSR110R131"		'HÞ•Ê„ˆÚ•\
'CONST AR_GSR140 = "GSR140R120"		'•Ô•i–¾×‘             2007/12/14 ”pŽ~
'CONST AR_GSR160 = "GSR160R120"		'HÞ•ÊŽd“ü•\(HÞ’PˆÊ) 2007/12/14 ”pŽ~

CONST AR_GUR040 = "GUR040R103"		'¿‹·Šzˆê——
CONST AR_GUR050 = "GUR050R105"		'”„Š|Œ³’ 

%>
