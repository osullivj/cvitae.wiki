Back in Q2 2014 I was coming to the end of two years contracting back at Barclays. I had spent a couple of years helping out with a new BBG CHF page, a C++ XLL rebuild for Excel x64, a C++ Disruptor POC for rates, and a new BARX TradeBlotter in Java as well as BBG/360T FIX gateway in C++ on Linux for money markets. I found myself in yet another meeting, with a presenter walking us through yet another side deck, when I heard some familiar words: "the trader has prototyped the pricing in an Excel sheet. We just need a couple of C# devs for 6 months to turn it into a server". I've heard this before, thought I. And I've done it before too! During my previous, permie, tenure at Barclays I had helped two rates traders operate Excel pricing sheets as server processes on machine room blades: one of them market making rates options structures on LIFFE, and the other an exotic structured notes trader working new issues on a BBG page. MS recommends against this as Excel is a GUI app, and can raise a modal dialog on error, which is fatal for a pricing server! Nevertheless, with extreme care, Excel can be operated as a server process. But the test and deploy ergonomics are poor. The structured notes trader had a massive Excel sheet that took 30mins cache warming before it would respond to an F9. The sheet in question did employ three XLLs: one BBG, one BarCap quant, and my etrading XLL. There was a bunch of very slow shonky VB DB stuff for trade capture in there too. We replaced that with linear rates trade capture for STP, and C++ pricing servers. The pricing servers took six months to get the code aligned with the spreadsheet. And then the pricing servers were subject to a slower change process than a trader controlled sheet. Surely we can do this better, I thought. Surely this is a repeating pattern? Why not build a real server engine that can take a trader sheet, and run it as is on a server, without the GUI and threading issues of Excel itself? Then we'd have the best of both worlds: the rapid cycle time of Excel coupled with robust scalable server deployment. All I needed to do was build a server that emulates Excel's calculation engine, XLL addins and all.

So I set to work building SpreadServe. There were many twists and turns along the way. I got a huge leg up by using the OpenOffice calc engine, which emulates the core Excel functions identically. One key technical challenge was getting OpenOffice's calc engine to invoke functions in an Excel XLL. To do that you need some code that can invoke a function in the XLL without knowing the function signature compile time. There was an awful lot of scaffolding code to handle Excel XLL gubbins like XLOPER, and similar on the OpenOffice calc engine side. But at the core was this function. And this is the last time I wrote any assembler by hand. It illustrates the problem neatly: we have a pointer to a function that takes N params cdecl style, and an array of N params. So we drop into x86 to push the N params on to the stack, invoke the function, then tidy on return.

```
bool XLLDispatcher::Invoke( void* doc, int* xyz, const char* func, void** scparms, int* types, void* refs)
{
	XLLModule* mod = GetModule( func);
	if ( !mod) {
		printf( "~X Invoke GetModule( %s) failed.\x01E", func);
		return false;
	}
	XLLFuncDefn* xfd = mod->GetXLLFuncDefn( func);
	if ( !xfd) {
		printf( "~X Invoke GetXLLFuncDefn( %s) failed.\x01E", func);
		return false;
	}
	oslGenericFunction xf = mod->GetXLLFunc( func);
	if ( !xf) {
		printf( "~X Invoke GetXLLFunc( %s) failed.\x01E", func);
		return false;
	}
	// parmCount and parmTypes should tell us what's in void** parms.
	int parmCount = xfd->GetParmCount( );
	IntVec& scParmTypes = xfd->GetSCParmTypes( );
	CharVec& xlParmTypes = xfd->GetXLParmTypes( );

	// funcs like xlfRtd need to know which XLL is invoking them, so we'll Push
	// the module name
	mod->Push( );

	printf( "~X ENTR %s invoker(%d,%d,%d)\x01E", func, xyz[0], xyz[1], xyz[2]);
	// Iterate over parms, constructing a list of XL parms.
	// NB element 0 in scparms is the return value
	void* xlparms[SSMAXPARMS];
	memset( xlparms, 0, sizeof( void*) * SSMAXPARMS);
	if ( !BuildXLLParms( scparms, parmCount, scParmTypes, xlParmTypes, xlparms, types, refs)) {
		printf( "~X Invoke BuildXLLParms( ) failed for %s.\x01E", func);
		return false;
	}

	// So that Excel4( ) invocations from xlcall32 that call into XLLDispatcher
	// can figure out the current cell.
	m_XYZ = xyz;
	// Some implementations in xlcall32.dll may need to access the document contents.
	// So SC passes us the doc ptr, and we use it to implement GetValue( )
	m_Doc = doc;
	// We don't pop parms after call for stdcall. Remember that SC has the ret val
	// in elem 0 of the array. The XLL func will give us the ret val as an actual
	// ret val - see assembler below, and note how we don't push the elem at xlparms[0],
	// we fall through to the end of the loop at that point.
	CallConv cc = mod->GetCallConv( );
	int parmBytes = ( parmCount - 1) * 4;		// -1 cos scparms[0] is the ret val and we don't want to stack it
	int parmPop = ( cc == Cdecl ? parmBytes : 0);
	void*	rvInt = 0;		// int or ptr ret val
	double	rvDbl = 0.0;
	int xlpaddr = ( int)xlparms;
	
	// Then asm code to do a cdecl dispatch and call xf.
	// TODO: fastcall etc. Also x64?
	__asm {	// push parms onto stack in reverse order
			push eax					// save eax
			cmp parmBytes, 0			// check for 0 parms
			je xc
			mov eax, xlpaddr			// point to start of parms
			add eax, parmBytes			// point to last parm
		pp: push [eax]					// stack a parm
			sub eax, 4					// point to next parm
			cmp eax, xlpaddr			// have we hit the start yet
			jg pp						// if eax > xlparms goto pp
		xc:	call xf
			add esp, parmPop			// pop parms if cdecl
			mov rvInt, eax				// int or ptr retvals are in eax
			fst rvDbl					// float ret vals are in st0
			pop eax						// restore eax
	}
	m_XYZ = 0;
	ReleaseXLLParms( parmCount, scParmTypes, xlParmTypes, xlparms);
	ProcessRetVal( scparms[0], rvInt, rvDbl, xlParmTypes[0], scParmTypes[0], refs, mod);
	mod->Pop( );
	printf( "~X EXIT %s.\x01E", func);
	return true;
}
```


