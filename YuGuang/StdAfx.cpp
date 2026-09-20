// stdafx.cpp : source file that includes just the standard includes
//	YuGuang.pch will be the pre-compiled header
//	stdafx.obj will contain the pre-compiled type information

#include "stdafx.h"

void init_bm();
extern "C" void YG_InitSynchronization();
extern "C" void YG_DestroySynchronization();

BOOL APIENTRY DllMain( HANDLE hModule, 
                       DWORD  ul_reason_for_call, 
                       LPVOID lpReserved
					 )
{
    if (ul_reason_for_call == DLL_PROCESS_ATTACH)
    {
        YG_InitSynchronization();
        init_bm();
    }
    else if (ul_reason_for_call == DLL_PROCESS_DETACH)
    {
        YG_DestroySynchronization();
    }
    return TRUE;
}
