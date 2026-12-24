#include <windows.h>
#include <activscp.h>
#include <objsafe.h>
#include <stdio.h>

#include "jujube.h"

#include <random>
#include <locale.h>
#include <stdlib.h>

//#define DEBUG(...) fprintf(stderr, __VA_ARGS__);fflush(stderr);
#define DEBUG(...) 









class ActiveScriptError : public EXCEPINFO, public IActiveScriptError{
private:
    volatile LONG   m_refc = 1;

public:
    ULONG   ulLineNumber;
    LONG    lCharacterPosition;
    BSTR    bstrSourceLine;

public:
    ActiveScriptError(const EXCEPINFO& r){
        wCode = r.wCode;
        wReserved = r.wReserved;
        bstrSource = SysAllocString(r.bstrSource);
        bstrDescription = SysAllocString(r.bstrDescription);
        bstrHelpFile = SysAllocString(r.bstrHelpFile);
        dwHelpContext = r.dwHelpContext;
        pvReserved = nullptr;
        pfnDeferredFillIn = nullptr;
        scode = r.scode;

        ulLineNumber = 0;
        lCharacterPosition = -1;
        bstrSourceLine = nullptr;
    }
    ActiveScriptError(
        LPCWSTR pSource_,
        LPCWSTR pDescription_,
        SCODE   scode_,
        ULONG   ulLineNumber_,
        LONG    lCharacterPosition_,
        LPCWSTR pSourceLine_
    ){
        wCode = 0;
        wReserved = 0;
        bstrSource = SysAllocString(pSource_);
        bstrDescription = SysAllocString(pDescription_);
        bstrHelpFile = nullptr;
        dwHelpContext = 0;
        pvReserved = nullptr;
        pfnDeferredFillIn = nullptr;
        scode = scode_;

        ulLineNumber = ulLineNumber_;
        lCharacterPosition = lCharacterPosition_;
        bstrSourceLine = SysAllocString(pSourceLine_);
    }
    virtual ~ActiveScriptError(){
        SysFreeString(bstrSource);
        SysFreeString(bstrDescription);
        SysFreeString(bstrHelpFile);
        SysFreeString(bstrSourceLine);
    }

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) {
        return E_NOTIMPL;
    }
    ULONG STDMETHODCALLTYPE AddRef() { return InterlockedIncrement(&m_refc); }
    ULONG STDMETHODCALLTYPE Release(){ LONG refc = InterlockedDecrement(&m_refc); if(!refc){ delete this; return 0; } return refc; }

    virtual /* [local] */ HRESULT STDMETHODCALLTYPE GetExceptionInfo(
        /* [out] */ EXCEPINFO* pexcepinfo)
    {
        pexcepinfo->wCode = wCode;
        pexcepinfo->wReserved = wReserved;
        pexcepinfo->bstrSource = SysAllocString(bstrSource);
        pexcepinfo->bstrDescription = SysAllocString(bstrDescription);
        pexcepinfo->bstrHelpFile = SysAllocString(bstrHelpFile);
        pexcepinfo->dwHelpContext = dwHelpContext;
        pexcepinfo->pvReserved = pvReserved;
        pexcepinfo->pfnDeferredFillIn = pfnDeferredFillIn;
        pexcepinfo->scode = scode;
        return S_OK;
    }

    virtual HRESULT STDMETHODCALLTYPE GetSourcePosition(
        /* [out] */ __RPC__out DWORD* pdwSourceContext,
        /* [out] */ __RPC__out ULONG* pulLineNumber,
        /* [out] */ __RPC__out LONG* plCharacterPosition)
    {
        *pdwSourceContext = 0;
        *pulLineNumber = ulLineNumber;
        *plCharacterPosition = lCharacterPosition;
        return S_OK;
    }

    virtual HRESULT STDMETHODCALLTYPE GetSourceLineText(
        /* [out] */ __RPC__deref_out_opt BSTR* pbstrSourceLine)
    {
        *pbstrSourceLine = SysAllocString(bstrSourceLine);
        return S_OK;
    }
};









class VBScript : public IDispatch{
public:
    typedef HRESULT (VBScript::*invoke_t)(DISPID, REFIID, LCID, WORD, DISPPARAMS*, VARIANT*, EXCEPINFO*, UINT*);
    enum{ DISPID_FORADDEDITEMDISP = 0x10000 };

private:
    volatile LONG       m_refc   = 1;

    static std::vector<invoke_t>     s_invokes;
    static int                       s_disps_n;
    static std::map<istring, DISPID> s_disps_ids;
    static std::vector<_variant_t>   s_disps;

    std::mt19937_64 m_rnd;
    double          m_rnd_last;

    std::vector<_com_ptr_t<_com_IIID<IClassFactory, &IID_IClassFactory> > > m_cfs;

    struct itemid{_disp_ptr_t p; DISPID id;};
    std::vector<itemid>                                                     m_ids;

public:
    VBScript(){
DEBUG("%s\n", __func__)
        std::random_device rd;
        m_rnd.seed(rd());
        m_rnd_last = (m_rnd()>>11) / 9007199254740992.0;
    }
    virtual ~VBScript(){
DEBUG("%s\n", __func__)
    }

    void Clear(){
        m_pProcessor = nullptr;
        m_addedItems.clear();
        m_ids.clear();
    }

public:
    IDispatch* m_pProcessor = nullptr; // weak ptr

    std::vector<_disp_ptr_t> m_addedItems;

private:
    static VARIANT* GetArg(DISPPARAMS* pDispParams, int idx, VARIANT* pDefault){
        int i = (int)pDispParams->cArgs - 1 - idx;
        if(0 <= i){
            VARIANT* pv = &pDispParams->rgvarg[i];
            if(pv->vt == (VT_BYREF|VT_VARIANT) && pv->pvarVal) pv = pv->pvarVal;
            if(pv->vt != VT_ERROR) return pv;
        }
        return pDefault;
    }

    static HRESULT GetArgStrict(DISPPARAMS* pDispParams, int idx, VARIANT* pDefault, VARIANT*& out){
        int i = (int)pDispParams->cArgs - 1 - idx;
        if(0 <= i){
            VARIANT* pv = &pDispParams->rgvarg[i];
            if(pv->vt == (VT_BYREF|VT_VARIANT) && pv->pvarVal) pv = pv->pvarVal;
            if(pv->vt == VT_ERROR) return DISP_E_TYPEMISMATCH;
            out = pv;
            return S_OK;
        }
        out = pDefault;
        return S_OK;
    }

    static HRESULT ResolveByRefAndDefaultProp(VARIANT*& pv, _variant_t& tmp, LCID lcid, bool ignoreError = false, EXCEPINFO* pExcepInfo = nullptr){
        if(!pv)                 return E_INVALIDARG;
        if(tmp.vt != VT_EMPTY)  return E_INVALIDARG;

        if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;

        if(pv->vt == VT_DISPATCH){
            if(!pv->pdispVal) return ignoreError ? S_OK : VBS_E_OBJECTNOTSET;

            DISPPARAMS dp = { nullptr, nullptr, 0, 0 };
            HRESULT hr = pv->pdispVal->Invoke(DISPID_VALUE, IID_NULL, lcid, DISPATCH_PROPERTYGET | DISPATCH_METHOD, &dp, &tmp, (ignoreError ? nullptr : pExcepInfo), nullptr);
            if(FAILED(hr)){
                return ignoreError ? S_OK : hr;
            }

            pv = &tmp;
            if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;
        }

        return S_OK;
    }

    static HRESULT ChangeArgTypeAndBSTRRegularize(VARIANT*& pv, _variant_t& tmp, VARTYPE vt, LCID lcid, bool allowNull = false, EXCEPINFO* pExcepInfo = nullptr){
        HRESULT hr = ResolveByRefAndDefaultProp(pv, tmp, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv->vt == VT_DISPATCH || pv->vt == (VT_BYREF|VT_DISPATCH)){
            return DISP_E_TYPEMISMATCH;
        }
        if(pv->vt == VT_ERROR){
            return E_INVALIDARG;
        }
        if(pv->vt == VT_NULL){
            return allowNull ? S_OK : VBS_E_INVALIDUSEOFNULL;
        }
        if(pv->vt == vt){
            if(pv->vt == VT_BSTR && !pv->bstrVal){
                tmp = L"";
                pv = &tmp;
            }
            return S_OK;
        }

        if(vt == VT_I8 && (pv->vt == VT_CY || pv->vt == (VT_BYREF|VT_CY))){
            // Work around oleaut32 VarI8FromCy rounding bug on negative CY values
            long long raw = (pv->vt == VT_CY) ? pv->cyVal.int64 : (pv->pcyVal ? pv->pcyVal->int64 : 0);
            long long q = raw / 10000;
            long long r = raw % 10000;
            if(r > 5000 || (r == 5000 && (q & 1))) ++q;
            else if(r < -5000 || (r == -5000 && (q & 1))) --q;
            tmp.Clear();
            tmp.vt = VT_I8;
            tmp.llVal = q;
            pv = &tmp;
            return S_OK;
        }

        hr = VariantChangeType(&tmp, pv, (vt == VT_BSTR ? VARIANT_ALPHABOOL : 0), vt);
        if(FAILED(hr)) return hr;

        pv = &tmp;

        if(pv->vt == VT_BSTR && !pv->bstrVal) pv->bstrVal = SysAllocString(L"");
        return S_OK;
    }

public:
    // IDispatch
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject){ return E_NOTIMPL; }
    ULONG STDMETHODCALLTYPE AddRef(){ return InterlockedIncrement(&m_refc); }
    ULONG STDMETHODCALLTYPE Release(){ LONG refc = InterlockedDecrement(&m_refc); if(!refc){ delete this; return 0; } return refc; }

    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT *pctinfo){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT iTInfo, LCID lcid, ITypeInfo **ppTInfo){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID riid, LPOLESTR *rgszNames, UINT cNames, LCID lcid, DISPID *rgDispId){
        auto foundC = s_disps_ids.find(*rgszNames);
        if(foundC != s_disps_ids.end()){
            *rgDispId = foundC->second;
            return (s_disps[*rgDispId].vt == VT_ERROR) ? S_OK : S_FALSE;
        }else{
            wchar_t path[256];{
                wcsncpy(path, *rgszNames, 256)[255] = L'\0';
                for(size_t i=0; path[i]; ++i) path[i] = toupper(path[i]);
            }

            HMODULE hm = LoadLibraryW(path);
            if(hm){
                LPFNGETCLASSOBJECT pfn =  (LPFNGETCLASSOBJECT)GetProcAddress(hm, "DllGetClassObject");
                if(pfn){
                    IClassFactory* cf = (IClassFactory*)*rgszNames;
                    if( SUCCEEDED(pfn(CLSID_NULL, IID_IClassFactory, (void**)&cf)) ){
                        m_cfs.push_back(nullptr);
                        m_cfs.back().Attach(cf);

                        *rgDispId = s_disps_n + (m_cfs.size()-1);
                        return S_OK;
                    }
                }
            }
        }

        auto i = m_addedItems.begin();
        while(i != m_addedItems.end()){
            DISPID inner_id = 0;
            if(SUCCEEDED((*i)->GetIDsOfNames(riid, rgszNames, cNames, lcid, &inner_id))){
                *rgDispId = DISPID_FORADDEDITEMDISP + (DISPID)m_ids.size();
                m_ids.push_back( {*i, inner_id} );

                return S_OK;
            }
            ++i;
        }

        return DISP_E_UNKNOWNNAME;
    }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(DISPID_FORADDEDITEMDISP <= dispIdMember){
            size_t i = (size_t)(dispIdMember - DISPID_FORADDEDITEMDISP);
            if(i < m_ids.size()){
                return m_ids[i].p->Invoke(m_ids[i].id, riid, lcid, wFlags, pDispParams, pVarResult, pExcepInfo, puArgErr);
            }
            return DISP_E_MEMBERNOTFOUND;
        }else
        if(dispIdMember < s_disps_n){
            invoke_t f = s_invokes[dispIdMember];
            if(f){
                return (this->*f)(dispIdMember, riid, lcid, wFlags, pDispParams, pVarResult, pExcepInfo, puArgErr);
            }else{
                _variant_t& v = s_disps[dispIdMember];
                return VariantCopy(pVarResult, &v);
            }
        }else{
            IDispatch* obj = (IDispatch*)pDispParams;
            if(SUCCEEDED(m_cfs[dispIdMember-s_disps_n]->CreateInstance(nullptr, IID_IDispatch, (void**)&obj))){
                pVarResult->vt = VT_DISPATCH;
                pVarResult->pdispVal = obj;
                return S_OK;
            }
        }

        return E_FAIL;
    }

    // DISPID_VALUE
    HRESULT _(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return E_NOTIMPL;
    }

    // functions
    HRESULT vbCreateObject(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        CLSID clsid;
        if(
            SUCCEEDED( hr = (pv1->bstrVal[0] == L'{') ? CLSIDFromString(pv1->bstrVal, &clsid) : CLSIDFromProgID(pv1->bstrVal, &clsid) ) &&
            SUCCEEDED( hr = CoCreateInstance(clsid, nullptr, CLSCTX_INPROC_SERVER|CLSCTX_LOCAL_SERVER, IID_IDispatch, (void**)&pVarResult->pdispVal) )   &&
        true){
            pVarResult->vt = VT_DISPATCH;
        }

        return hr;
    }

    HRESULT vbGetObject(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if( SUCCEEDED( hr = CoGetObject(pv1->bstrVal, nullptr, IID_IDispatch, (void**)&pVarResult->pdispVal) ) ){
            pVarResult->vt = VT_DISPATCH;
        }

        return hr;
    }

    HRESULT vbTypeName(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;

        BSTR name = nullptr;

        VARTYPE mvt = (pv->vt & VT_TYPEMASK);
        if(mvt == VT_EMPTY){
            name = SysAllocString(L"Empty");
        }else
        if(mvt == VT_NULL){
            name = SysAllocString(L"Null");
        }else
        if(mvt == VT_I1 || mvt == VT_UI1){
            name = SysAllocString(L"Byte");
        }else
        if(mvt == VT_I2 || mvt == VT_UI2){
            name = SysAllocString(L"Integer");
        }else
        if(mvt == VT_I4 || mvt == VT_UI4){
            name = SysAllocString(L"Long");
        }else
        if(mvt == VT_I8 || mvt == VT_UI8){
            name = SysAllocString(L"Longlong");
        }else
        if(mvt == VT_R4){
            name = SysAllocString(L"Single");
        }else
        if(mvt == VT_R8){
            name = SysAllocString(L"Double");
        }else
        if(mvt == VT_CY){
            name = SysAllocString(L"Currency");
        }else
        if(mvt == VT_DATE){
            name = SysAllocString(L"Date");
        }else
        if(mvt == VT_BSTR){
            name = SysAllocString(L"String");
        }else
        if(mvt == VT_DISPATCH){
            if(pv->pdispVal){
                name = SysAllocString(L"Object");
            }else{
                name = SysAllocString(L"Nothing");
            }
        }else
        if(mvt == VT_UNKNOWN){
            name = SysAllocString(L"Unknown");
        }else
        if(mvt == VT_BOOL){
            name = SysAllocString(L"Boolean");
        }else
        if(mvt == VT_DECIMAL){
            name = SysAllocString(L"Decimal");
        }else
        if(mvt == VT_ERROR){
            name = SysAllocString(L"Error");
        }else
        if(mvt == VT_VARIANT){
            name = SysAllocString(L"Variant");
        }else
        {
            //none
        }

        if(name){
            if(pv->vt & VT_ARRAY){
                std::wstring s(name);
                SysFreeString(name);
                name = SysAllocString( (s+L"()").c_str() );
            }

            pVarResult->vt = VT_BSTR;
            pVarResult->bstrVal = name;
            return S_OK;
        }

        return E_FAIL;
    }

    HRESULT vbVarDump(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;

        std::wstring s;

        VARTYPE mvt = (pv->vt & VT_TYPEMASK);
        if(mvt == VT_EMPTY){
            s += (std::wstring)L"Empty";
        }else
        if(mvt == VT_NULL){
            s += (std::wstring)L"Null";
        }else
        if(mvt == VT_UI1){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%u", pv->bVal);
            s += (std::wstring)L"Byte(" + buf + L")";
        }else
        if(mvt == VT_UI2){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%hu", pv->uiVal);
            s += (std::wstring)L"Integer(" + buf + L")";
        }else
        if(mvt == VT_I4){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%d", pv->lVal);
            s += (std::wstring)L"Long(" + buf + L")";
        }else
        if(mvt == VT_I8 || mvt == VT_UI8){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%lld", pv->llVal);
            s += (std::wstring)L"Longlong(" + buf + L")";
        }else
        if(mvt == VT_R8){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%g", pv->dblVal);
            s += (std::wstring)L"Double(" + buf + L")";
        }else
        if(mvt == VT_BSTR){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%u", SysStringLen(pv->bstrVal));
            s += (std::wstring)L"String(" + buf + L") \"" + pv->bstrVal + L"\"";
        }else
        if(mvt == VT_DISPATCH){
            if(pv->pdispVal){
                s += (std::wstring)L"Object";
                //### show JSON strin when this is json-object.
            }else{
                s += (std::wstring)L"Nothing";
            }
        }else
        if(mvt == VT_BOOL){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%ls", pv->boolVal==VARIANT_TRUE ? L"true" : L"false");
            s += (std::wstring)L"Boolean(" + buf + L")";
        }else
        if(mvt == VT_VARIANT){
            s += (std::wstring)L"Variant";
        }else
        {
            s += (std::wstring)L"[Unknown]";
        }

        if(pv->vt & VT_ARRAY){
            wchar_t buf[0xff];
            swprintf(buf, 0xff, L"%u", pv->parray->rgsabound[0].cElements); //### many dimension
            s += (std::wstring)L" Array(" + buf + L")";
            //### show array elements
        }

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocString(s.c_str());

        return S_OK;
    }

    HRESULT vbVarType(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ResolveByRefAndDefaultProp(pv, v, lcid, true);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_UI8;
        pVarResult->llVal = pv->vt & ~VT_BYREF;

        return S_OK;
    }

    HRESULT vbIsArray(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ResolveByRefAndDefaultProp(pv, v, lcid, true);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_BOOL;
        pVarResult->boolVal = (pv->vt & VT_ARRAY) ? VARIANT_TRUE : VARIANT_FALSE;

        return S_OK;
    }

    HRESULT vbIsObject(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;

        pVarResult->vt = VT_BOOL;
        pVarResult->boolVal = (pv->vt == VT_DISPATCH) ? VARIANT_TRUE : VARIANT_FALSE;

        return S_OK;
    }

    HRESULT vbIsEmpty(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ResolveByRefAndDefaultProp(pv, v, lcid, true);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_BOOL;
        pVarResult->boolVal = (pv->vt == VT_EMPTY) ? VARIANT_TRUE : VARIANT_FALSE;

        return S_OK;
    }

    HRESULT vbIsNull(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ResolveByRefAndDefaultProp(pv, v, lcid, true);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_BOOL;
        pVarResult->boolVal = (pv->vt == VT_NULL) ? VARIANT_TRUE : VARIANT_FALSE;

        return S_OK;
    }

    HRESULT vbIsDate(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;

        _variant_t v;
        bool b = SUCCEEDED( VariantChangeType(&v, pv, 0, VT_DATE) );

        pVarResult->vt = VT_BOOL;
        pVarResult->boolVal = b ? VARIANT_TRUE : VARIANT_FALSE;

        return S_OK;
    }

    HRESULT vbIsNumeric(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;

        _variant_t v1, v2;
        bool b = SUCCEEDED( VariantChangeType(&v1, pv, 0, VT_I8) ) || SUCCEEDED( VariantChangeType(&v2, pv, 0, VT_R8) );

        pVarResult->vt = VT_BOOL;
        pVarResult->boolVal = b ? VARIANT_TRUE : VARIANT_FALSE;

        return S_OK;
    }

    HRESULT vbCBool(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_BOOL, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCByte(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_UI1, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCCur(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_CY, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCDate(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_DATE, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCDbl(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCInt(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_I2, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCLng(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_I4, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCLnglng(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_I8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCSng(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_R4, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbCStr(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(!( pDispParams->cArgs == 1 )) return E_INVALIDARG;

        VARIANT* pv = pDispParams->rgvarg;
        _variant_t v;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv, v, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv == &v){ *pVarResult = v.Detach(); return S_OK; }
        return VariantCopy(pVarResult, pv);
    }

    HRESULT vbLBound(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_I8,0,0,0,{1}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;

        _variant_t v1, v2;
        HRESULT hr;
        if(FAILED(hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_I8, lcid, false, pExcepInfo))) return hr;

        if(!( pv1->vt&VT_ARRAY )) return E_INVALIDARG;
        SAFEARRAY* psa = (pv1->vt & VT_BYREF) ? (pv1->pparray ? *pv1->pparray : nullptr) : pv1->parray;
        if(!psa || pv2->llVal <= 0) return E_INVALIDARG;

        long res;
        if( SUCCEEDED( hr = SafeArrayGetLBound(psa, (UINT)pv2->llVal, &res ) ) ){
            pVarResult->vt = VT_I8;
            pVarResult->llVal = res;
            return S_OK;
        }

        return hr;
    }

    HRESULT vbUBound(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_I8,0,0,0,{1}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;

        _variant_t v1, v2;
        HRESULT hr;
        if(FAILED(hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_I8, lcid, false, pExcepInfo))) return hr;

        if(!( pv1->vt&VT_ARRAY )) return E_INVALIDARG;
        SAFEARRAY* psa = (pv1->vt & VT_BYREF) ? (pv1->pparray ? *pv1->pparray : nullptr) : pv1->parray;
        if(!psa || pv2->llVal <= 0) return E_INVALIDARG;

        long res;
        if( SUCCEEDED( hr = SafeArrayGetUBound(psa, (UINT)pv2->llVal, &res ) ) ){
            pVarResult->vt = VT_I8;
            pVarResult->llVal = res;
            return S_OK;
        }
        
        return hr;
    }

    HRESULT vbArray(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        SAFEARRAYBOUND sab{pDispParams->cArgs, 0};
        SAFEARRAY* sa = SafeArrayCreate(VT_VARIANT, 1, &sab);

        VARIANT* data;
        SafeArrayAccessData(sa, (void**)&data);
        {
            int i = pDispParams->cArgs;
            while(i--){
                VARIANT* pv = &pDispParams->rgvarg[i];
                if(pv->vt == (VT_BYREF|VT_VARIANT)) pv = pv->pvarVal;

                VariantCopy(&data[pDispParams->cArgs-1-i], pv);
            }
        }
        SafeArrayUnaccessData(sa);

        pVarResult->vt = (VT_ARRAY|VT_VARIANT);
        pVarResult->parray = sa;

        return S_OK;
    }

    HRESULT vbRandomize(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        int an = pDispParams->cArgs;
        if(0 < an){
            VARIANT* pv1 = &pDispParams->rgvarg[an-1];
            _variant_t v1;
            HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
            if(FAILED(hr)) return hr;
            m_rnd.seed((uint64_t)(long long)pv1->dblVal);
        }else{
            std::random_device rd;
            m_rnd.seed(rd());
        }

        m_rnd_last = (m_rnd()>>11) / 9007199254740992.0;
        
        return S_OK;
    }

    HRESULT vbRnd(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1(1.0);

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(pv1->dblVal < 0.0){
            m_rnd.seed((uint64_t)(long long)pv1->dblVal);
            m_rnd_last = (m_rnd()>>11) / 9007199254740992.0;
        }else
        if(0.0 < pv1->dblVal){
            m_rnd_last = (m_rnd()>>11) / 9007199254740992.0;
        }else
        {
            // none
        }

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = m_rnd_last;

        return S_OK;
    }

    HRESULT vbInt(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_DISPATCH || pv1->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;
        if(pv1->vt == VT_ERROR) return E_INVALIDARG;

        _variant_t v;
        if( SUCCEEDED( hr = VarInt(pv1, &v) ) ){
            *pVarResult = v.Detach();
            return S_OK;
        }
        
        return hr;
    }

    HRESULT vbFix(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_DISPATCH || pv1->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;
        if(pv1->vt == VT_ERROR) return E_INVALIDARG;

        _variant_t v;
        if( SUCCEEDED( hr = VarFix(pv1, &v) ) ){
            *pVarResult = v.Detach();
            return S_OK;
        }
        
        return hr;
    }

    HRESULT vbRound(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_I4,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;

        _variant_t v1, v2;
        HRESULT hr;
        if(FAILED(hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo))) return hr;
        if(pv1->vt == VT_DISPATCH || pv1->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;
        if(pv1->vt == VT_ERROR) return E_INVALIDARG;
        if(pv1->vt == VT_NULL)  return VBS_E_INVALIDUSEOFNULL;

        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_I4, lcid, false, pExcepInfo))) return hr;
        if(pv2->lVal < 0) return E_INVALIDARG;

        _variant_t v;
        if( SUCCEEDED( hr = VarRound(pv1, (int)pv2->lVal, &v) ) ){
            *pVarResult = v.Detach();
            return S_OK;
        }
        
        return hr;
    }

    HRESULT vbSgn(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_I8;
        if(pv1->dblVal < 0.0){
            pVarResult->llVal = -1;
        }else
        if(0.0 < pv1->dblVal){
            pVarResult->llVal = +1;
        }else{
            pVarResult->llVal =  0;
        }
        return S_OK;
    }

    HRESULT vbAbs(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_DISPATCH || pv1->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;
        if(pv1->vt == VT_ERROR) return E_INVALIDARG;

        _variant_t v;
        if( SUCCEEDED( hr = VarAbs(pv1, &v) ) ){
            *pVarResult = v.Detach();
            return S_OK;
        }
        
        return hr;
    }

    HRESULT vbSqr(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if( pv1->dblVal < 0.0 ) return E_INVALIDARG;

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = std::sqrt(pv1->dblVal);
        return S_OK;
    }

    HRESULT vbSin(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = std::sin(pv1->dblVal);
        return S_OK;
    }

    HRESULT vbCos(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = std::cos(pv1->dblVal);
        return S_OK;
    }

    HRESULT vbTan(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = std::tan(pv1->dblVal);
        return S_OK;
    }

    HRESULT vbAtn(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = std::atan(pv1->dblVal);
        return S_OK;
    }

    HRESULT vbLog(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if( pv1->dblVal <= 0.0 ) return E_INVALIDARG;

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = std::log(pv1->dblVal);
        return S_OK;
    }

    HRESULT vbExp(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_R8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = std::exp(pv1->dblVal);
        if(isinf(pVarResult->dblVal)){
            return CTL_E_OVERFLOW;
        }
        return S_OK;
    }

    HRESULT vbLen(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        pVarResult->vt = VT_I8;
        pVarResult->llVal = SysStringLen(pv1->bstrVal);
        
        return S_OK;
    }

    HRESULT vbLeft(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;

        _variant_t v1, v2;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true,  pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(pv2->llVal < 0) return E_INVALIDARG;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT pos = 0;
        if(SysStringLen(pv1->bstrVal) < pos) pos = 0;
        UINT len = pv2->llVal;
        if(SysStringLen(pv1->bstrVal)-pos < len) len = SysStringLen(pv1->bstrVal)-pos;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(pv1->bstrVal+pos, len);

        return S_OK;
    }

    HRESULT vbRight(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;

        _variant_t v1, v2;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true,  pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(pv2->llVal < 0) return E_INVALIDARG;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT pos = SysStringLen(pv1->bstrVal) - pv2->llVal;
        if(SysStringLen(pv1->bstrVal) < pos) pos = 0;
        UINT len = pv2->llVal;
        if(SysStringLen(pv1->bstrVal)-pos < len) len = SysStringLen(pv1->bstrVal)-pos;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(pv1->bstrVal+pos, len);

        return S_OK;
    }

    HRESULT vbMid(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd3{ {{{VT_I8,0,0,0,{INT64_MAX}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;
        VARIANT* pv3 = (0 <= an-3) ? &pDispParams->rgvarg[an-3] : &vd3;

        _variant_t v1, v2, v3;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true,  pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(pv2->llVal <= 0 || pv3->llVal < 0) return E_INVALIDARG;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT pos = pv2->llVal-1;
        if(SysStringLen(pv1->bstrVal) < pos) pos = SysStringLen(pv1->bstrVal);
        UINT len = pv3->llVal;
        if(SysStringLen(pv1->bstrVal)-pos < len) len = SysStringLen(pv1->bstrVal)-pos;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(pv1->bstrVal+pos, len);

        return S_OK;
    }

    HRESULT vbLCase(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT len = SysStringLen(pv1->bstrVal);

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(nullptr, len);

        int i=0;
        while(i<len){
            pVarResult->bstrVal[i] = pv1->bstrVal[i];
            if(L'A'<=pVarResult->bstrVal[i] && pVarResult->bstrVal[i]<=L'Z'){
                pVarResult->bstrVal[i] += L'a' - L'A';
            }
            ++i;
        }

        return S_OK;
    }

    HRESULT vbUCase(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT len = SysStringLen(pv1->bstrVal);

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(nullptr, len);

        int i=0;
        while(i<len){
            pVarResult->bstrVal[i] = pv1->bstrVal[i];
            if(L'a'<=pVarResult->bstrVal[i] && pVarResult->bstrVal[i]<=L'z'){
                pVarResult->bstrVal[i] -= L'a' - L'A';
            }
            ++i;
        }

        return S_OK;
    }

    HRESULT vbLTrim(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT len = SysStringLen(pv1->bstrVal);

        int s=0;
        while(s<len && pv1->bstrVal[s]==L' ') ++s;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(pv1->bstrVal+s, len-s);

        return S_OK;
    }

    HRESULT vbRTrim(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT len = SysStringLen(pv1->bstrVal);

        int e=len-1;
        while(0<=e && pv1->bstrVal[e]==L' ') --e;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(pv1->bstrVal, e+1);

        return S_OK;
    }

    HRESULT vbTrim(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        UINT len = SysStringLen(pv1->bstrVal);

        int s=0;
        while(s<len && pv1->bstrVal[s]==L' ') ++s;
        int e=len-1;
        while(s<=e && pv1->bstrVal[e]==L' ') --e;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(pv1->bstrVal+s, (e+1)-s);

        return S_OK;
    }

    HRESULT vbInStr(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_I8,0,0,0,{1}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd3{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd4{ {{{VT_I8,0,0,0,{0}}}} };

        VARIANT* pv1 = nullptr;
        VARIANT* pv2 = nullptr;
        VARIANT* pv3 = nullptr;
        VARIANT* pv4 = nullptr;

        int an = pDispParams->cArgs;
        if(2 < an){
            pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
            pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;
            pv3 = (0 <= an-3) ? &pDispParams->rgvarg[an-3] : &vd3;
            pv4 = (0 <= an-4) ? &pDispParams->rgvarg[an-4] : &vd4;
        }else{
            pv1 = &vd1;
            pv2 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd2;
            pv3 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd3;
            pv4 = &vd4;
        }

        _variant_t v1, v2, v3, v4;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_BSTR, lcid, true,  pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_BSTR, lcid, true,  pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv4, v4, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(pv1->llVal <= 0) return E_INVALIDARG;
        if(pv2->vt == VT_NULL || pv3->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        int l = SysStringLen(pv3->bstrVal);
        int e = SysStringLen(pv2->bstrVal)-l;
        int i = pv1->llVal-1;
        while(i <= e){
            int cmp = pv4->llVal
                ? _wcsnicmp(pv2->bstrVal+i, pv3->bstrVal, l)
                : std::wcsncmp(pv2->bstrVal+i, pv3->bstrVal, l);
            if(cmp == 0) break;
            ++i;
        }

        pVarResult->vt = VT_I8;
        pVarResult->llVal = (i <= e) ? i+1 : 0;

        return S_OK;
    }

    HRESULT vbInStrRev(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd3{ {{{VT_I8,0,0,0,{-1}}}} };
        _variant_t vd4{ {{{VT_I8,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;
        VARIANT* pv3 = (0 <= an-3) ? &pDispParams->rgvarg[an-3] : &vd3;
        VARIANT* pv4 = (0 <= an-4) ? &pDispParams->rgvarg[an-4] : &vd4;

        _variant_t v1, v2, v3, v4;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv4, v4, VT_I8,   lcid, false, pExcepInfo))) return hr;

        int l = SysStringLen(pv2->bstrVal);
        int e = 0;
        int i = (0 < pv3->llVal) ? pv3->llVal-1 : SysStringLen(pv1->bstrVal)+pv3->llVal;
        while(e <= i){
            int cmp = pv4->llVal
                ? _wcsnicmp(pv1->bstrVal+i, pv2->bstrVal, l)
                : std::wcsncmp(pv1->bstrVal+i, pv2->bstrVal, l);
            if(cmp == 0) break;
            --i;
        }

        pVarResult->vt = VT_I8;
        pVarResult->llVal = (e <= i) ? i+1 : 0;

        return S_OK;
    }

    HRESULT vbStrComp(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd3{ {{{VT_I8,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;
        VARIANT* pv3 = (0 <= an-3) ? &pDispParams->rgvarg[an-3] : &vd3;

        _variant_t v1, v2, v3;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true,  pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_BSTR, lcid, true,  pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(pv1->vt == VT_NULL || pv2->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        pVarResult->vt = VT_I8;
        pVarResult->llVal = (pv3->llVal)
            ? _wcsicmp(pv1->bstrVal, pv2->bstrVal)
            : std::wcscmp(pv1->bstrVal, pv2->bstrVal);

        if(pVarResult->llVal) pVarResult->llVal /= std::abs(pVarResult->llVal);

        return S_OK;
    }

    HRESULT vbReplace(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd3{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd4{ {{{VT_I8,0,0,0,{1}}}} };
        _variant_t vd5{ {{{VT_I8,0,0,0,{-1}}}} };
        _variant_t vd6{ {{{VT_I8,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;
        VARIANT* pv3 = (0 <= an-3) ? &pDispParams->rgvarg[an-3] : &vd3;
        VARIANT* pv4 = (0 <= an-4) ? &pDispParams->rgvarg[an-4] : &vd4;
        VARIANT* pv5 = (0 <= an-5) ? &pDispParams->rgvarg[an-5] : &vd5;
        VARIANT* pv6 = (0 <= an-6) ? &pDispParams->rgvarg[an-6] : &vd6;

        _variant_t v1, v2, v3, v4, v5, v6;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv4, v4, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv5, v5, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv6, v6, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(pv4->llVal <= 0) return E_INVALIDARG;

        BSTR src = pv1->bstrVal;
        BSTR tgt = pv2->bstrVal;
        BSTR rpl = pv3->bstrVal;
        int s = pv4->llVal;
        int n = pv5->llVal;
        int (*cmp)(const wchar_t*, const wchar_t*, size_t) = (pv6->llVal) ? _wcsnicmp : std::wcsncmp;

        int lt = SysStringLen(tgt);
        if(0 < lt){
            std::wstring rs;

            int e = SysStringLen(src)-lt;
            int i = s-1;
            while( i <= e ){
                if(n && cmp(src+i, tgt, lt) == 0){
                    rs += rpl;
                    i += lt;
                    n -= (n < 0) ? 0 : 1;
                }else{
                    rs += src[i];
                    i += 1;
                }
            }
            rs += src+i;

            pVarResult->vt = VT_BSTR;
            pVarResult->bstrVal = SysAllocString(rs.c_str());
        }else{
            pVarResult->vt = VT_BSTR;
            pVarResult->bstrVal = SysAllocString(src);
        }

        return S_OK;
    }

    HRESULT vbStrReverse(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        UINT len = SysStringLen(pv1->bstrVal);
        BSTR s = SysAllocStringLen(nullptr, len);

        int i = 0;
        while(i < len){
            s[i] = pv1->bstrVal[len-1-i];
            ++i;
        }

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = s;

        return S_OK;
    }

    HRESULT vbString(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;
        VARIANT* pv2 = (0 <= an-2) ? &pDispParams->rgvarg[an-2] : &vd2;

        _variant_t v1, v2, v2n;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I8, lcid, false, pExcepInfo))) return hr;
        if(pv1->llVal < 0) return E_INVALIDARG;

        if(FAILED(hr = ResolveByRefAndDefaultProp(pv2, v2, lcid, false, pExcepInfo))) return hr;
        if(pv2->vt == VT_DISPATCH || pv2->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;

        wchar_t c = 0;
        if(pv2->vt == VT_BSTR){
            if(!pv2->bstrVal || SysStringLen(pv2->bstrVal) == 0) return E_INVALIDARG;
            c = pv2->bstrVal[0];
        }else{
            if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2n, VT_I8, lcid, false, pExcepInfo))) return hr;
            c = (wchar_t)pv2->llVal;
        }

        UINT len = pv1->llVal;
        BSTR s = SysAllocStringLen(nullptr, len);

        int i = 0;
        while(i < len){
            s[i] = c;
            ++i;
        }

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = s;

        return S_OK;
    }

    HRESULT vbSpace(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->llVal < 0) return E_INVALIDARG;

        UINT len = pv1->llVal;
        BSTR s = SysAllocStringLen(nullptr, len);
        wchar_t c = L' ';

        int i = 0;
        while(i < len){
            s[i] = c;
            ++i;
        }

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = s;

        return S_OK;
    }

    HRESULT vbChr(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        VARIANT* pv1 = GetArg(pDispParams, 0, &vd1);

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I4, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        CPINFO cpi = {};
        bool isDBCS = GetCPInfo(CP_ACP, &cpi) && cpi.MaxCharSize > 1;
        long v = pv1->lVal;
        if(isDBCS){
            if(v < -32768 || 65535 < v) return E_INVALIDARG;
        }else{
            if(v < 0 || 255 < v) return E_INVALIDARG;
        }

        unsigned short ch = (unsigned short)v;
        char mb[2];
        int mbLen;
        if(ch < 0x100){
            mb[0] = (char)ch;
            mbLen = 1;
        }else{
            mb[0] = (char)(ch >> 8);
            mb[1] = (char)(ch & 0xFF);
            mbLen = 2;
        }

        wchar_t wbuf[2] = { 0, 0 };
        int wlen = MultiByteToWideChar(CP_ACP, 0, mb, mbLen, wbuf, 2);
        if(wlen <= 0) return E_INVALIDARG;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocStringLen(wbuf, 1);

        return S_OK;
    }

    HRESULT vbChrW(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I8, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        BSTR s = SysAllocStringLen(nullptr, 1);
        s[0] = pv1->llVal;

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = s;

        return S_OK;
    }

    HRESULT vbAsc(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(SysStringLen(pv1->bstrVal) == 0) return E_INVALIDARG;
        if(!( 0x00<=pv1->bstrVal[0] && pv1->bstrVal[0]<0x100 )) return E_INVALIDARG;

        pVarResult->vt = VT_I8;
        pVarResult->llVal = pv1->bstrVal[0];

        return S_OK;
    }

    HRESULT vbAscW(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(SysStringLen(pv1->bstrVal) == 0) return E_INVALIDARG;

        pVarResult->vt = VT_I8;
        pVarResult->llVal = pv1->bstrVal[0];

        return S_OK;
    }

    HRESULT vbOct(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        VARIANT* pv1 = GetArg(pDispParams, 0, &vd1);

        _variant_t v0, v1;
        HRESULT hr = ResolveByRefAndDefaultProp(pv1, v0, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_DISPATCH || pv1->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;
        VARTYPE origVt = pv1->vt & ~VT_BYREF;

        unsigned long long val;
        if(origVt == VT_I8 || origVt == VT_UI8){
            hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I8, lcid, true, pExcepInfo);
            if(FAILED(hr)) return hr;
            val = (unsigned long long)pv1->llVal;
        }else{
            hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I4, lcid, true, pExcepInfo);
            if(FAILED(hr)) return hr;
            if(pv1->vt == VT_NULL){
                pVarResult->vt = VT_NULL;
                return S_OK;
            }
            if(origVt == VT_I2 || origVt == VT_BOOL){
                val = (unsigned short)pv1->lVal;
            }else
            if(origVt == VT_UI1){
                val = (unsigned char)pv1->lVal;
            }else{
                val = (unsigned long)pv1->lVal;
            }
        }

        wchar_t buf[22+1];    // log8(2^64) + NULL
        swprintf(buf, sizeof(buf)/sizeof(*buf), L"%llo", val);

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocString(buf);

        return S_OK;
    }

    HRESULT vbHex(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        VARIANT* pv1 = GetArg(pDispParams, 0, &vd1);

        _variant_t v0, v1;
        HRESULT hr = ResolveByRefAndDefaultProp(pv1, v0, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_DISPATCH || pv1->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;
        VARTYPE origVt = pv1->vt & ~VT_BYREF;

        unsigned long long val;
        if(origVt == VT_I8 || origVt == VT_UI8){
            hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I8, lcid, true, pExcepInfo);
            if(FAILED(hr)) return hr;
            val = (unsigned long long)pv1->llVal;
        }else{
            hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_I4, lcid, true, pExcepInfo);
            if(FAILED(hr)) return hr;
            if(pv1->vt == VT_NULL){
                pVarResult->vt = VT_NULL;
                return S_OK;
            }
            if(origVt == VT_I2 || origVt == VT_BOOL){
                val = (unsigned short)pv1->lVal;
            }else
            if(origVt == VT_UI1){
                val = (unsigned char)pv1->lVal;
            }else{
                val = (unsigned long)pv1->lVal;
            }
        }

        wchar_t buf[16+1];    // log16(2^64) + NULL
        swprintf(buf, sizeof(buf)/sizeof(*buf), L"%llX", val);

        pVarResult->vt = VT_BSTR;
        pVarResult->bstrVal = SysAllocString(buf);

        return S_OK;
    }

    HRESULT vbJoin(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L" ")}}}} };

        VARIANT* pv1 = GetArg(pDispParams, 0, &vd1);
        VARIANT* pv2 = GetArg(pDispParams, 1, &vd2);

        _variant_t v1, v2;
        HRESULT hr;
        if(FAILED(hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_BSTR, lcid, false, pExcepInfo))) return hr;

        if((pv1->vt & ~VT_BYREF) != (VT_ARRAY|VT_VARIANT)) return E_INVALIDARG;
        SAFEARRAY* psa = (pv1->vt & VT_BYREF) ? (pv1->pparray ? *pv1->pparray : nullptr) : pv1->parray;
        if(!psa || psa->cDims != 1) return E_INVALIDARG;

        std::wstring rs;
        hr = S_OK;

        VARIANT* data;
        SafeArrayAccessData(psa, (void**)&data);
        {
            int n = psa->rgsabound[0].cElements;
            int i = 0;
            while(i < n){
                _variant_t v;
                VARIANT* pvs = &data[i];
                hr = ChangeArgTypeAndBSTRRegularize(pvs, v, VT_BSTR, lcid, false, pExcepInfo);
                if(hr == VBS_E_INVALIDUSEOFNULL) hr = DISP_E_TYPEMISMATCH;
                if(FAILED(hr)) break;

                if(0 < i) rs += pv2->bstrVal;
                rs += pvs->bstrVal;

                ++i;
            }
        }
        SafeArrayUnaccessData(psa);

        if(SUCCEEDED(hr)){
            pVarResult->vt = VT_BSTR;
            pVarResult->bstrVal = SysAllocString(rs.c_str());
        }

        return hr;
    }

    HRESULT vbSplit(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L" ")}}}} };
        _variant_t vd3{ {{{VT_I8,0,0,0,{-1}}}} };
        _variant_t vd4{ {{{VT_I8,0,0,0,{0}}}} };

        VARIANT *pv1, *pv2, *pv3, *pv4;
        _variant_t v1, v2, v3, v4;
        HRESULT hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 0, &vd1, pv1))) return hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 1, &vd2, pv2))) return hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 2, &vd3, pv3))) return hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 3, &vd4, pv4))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_I8,   lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv4, v4, VT_I8,   lcid, false, pExcepInfo))) return hr;

        BSTR src = pv1->bstrVal;
        BSTR tgt = pv2->bstrVal;
        int n = pv3->llVal;
        int (*cmp)(const wchar_t*, const wchar_t*, size_t) = (pv4->llVal) ? _wcsnicmp : std::wcsncmp;

        std::vector<BSTR> rv;
        int ls = (int)SysStringLen(src);
        if(n && 0 < ls){
            n -= (n < 0) ? 0 : 1;

            int lt = (int)SysStringLen(tgt);
            int s = 0;
            if(0 < lt){
                int e = ls - lt;
                int i = 0;
                while( i <= e ){
                    if(n && cmp(src+i, tgt, lt) == 0){
                        rv.push_back( SysAllocStringLen(src+s, i-s) );
                        s = i + lt;
                        i = s;
                        n -= (n < 0) ? 0 : 1;
                    }else{
                        i += 1;
                    }
                }
            }
            rv.push_back( SysAllocStringLen(src+s, ls-s) );
        }

        // Make Array
        SAFEARRAYBOUND sab{(ULONG)rv.size(), 0};
        SAFEARRAY* sa = SafeArrayCreate(VT_VARIANT, 1, &sab);

        VARIANT* data;
        SafeArrayAccessData(sa, (void**)&data);
        {
            int i = 0;
            while(i < sab.cElements){
                data[i].vt = VT_BSTR;
                data[i].bstrVal = rv[i];
                rv[i] = nullptr;
                ++i;
            }
        }
        SafeArrayUnaccessData(sa);

        pVarResult->vt = (VT_ARRAY|VT_VARIANT);
        pVarResult->parray = sa;

        return S_OK;
    }

    HRESULT vbFilter(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd3{ {{{VT_BOOL,0,0,0,{VARIANT_TRUE}}}} };
        _variant_t vd4{ {{{VT_I8,0,0,0,{0}}}} };

        VARIANT *pv1, *pv2, *pv3, *pv4;
        _variant_t v1, v2, v3, v4;
        HRESULT hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 0, &vd1, pv1))) return hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 1, &vd2, pv2))) return hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 2, &vd3, pv3))) return hr;
        if(FAILED(hr = GetArgStrict(pDispParams, 3, &vd4, pv4))) return hr;
        if(FAILED(hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_BOOL, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv4, v4, VT_I8,   lcid, false, pExcepInfo))) return hr;

        if((pv1->vt & ~VT_BYREF) != (VT_ARRAY|VT_VARIANT)) return E_INVALIDARG;
        SAFEARRAY* psa = (pv1->vt & VT_BYREF) ? (pv1->pparray ? *pv1->pparray : nullptr) : pv1->parray;
        if(!psa || psa->cDims != 1) return E_INVALIDARG;

        BSTR tgt = pv2->bstrVal;
        int lt = SysStringLen(tgt);
        bool inc = (pv3->boolVal == VARIANT_TRUE);
        int (*cmp)(const wchar_t*, const wchar_t*, size_t) = (pv4->llVal) ? _wcsnicmp : std::wcsncmp;

        std::vector<_variant_t> rv;
        hr = S_OK;

        VARIANT* data;
        SafeArrayAccessData(psa, (void**)&data);
        {
            int n = psa->rgsabound[0].cElements;
            int i = 0;
            while(i < n){
                _variant_t ve;
                VARIANT* pve = &data[i];
                if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pve, ve, VT_BSTR, lcid, true, pExcepInfo))) break;

                bool hit = false;
                if(pve->vt != VT_NULL){
                    int e = (int)SysStringLen(pve->bstrVal) - lt;
                    int j = 0;
                    while(j <= e){
                        if(cmp(pve->bstrVal+j, tgt, lt) == 0){
                            hit = true;
                            break;
                        }
                        ++j;
                    }
                }

                if(hit == inc){
                    rv.emplace_back();
                    if(FAILED(hr = VariantCopy(&rv.back(), &data[i]))) break;
                }

                ++i;
            }
        }
        SafeArrayUnaccessData(psa);

        if(FAILED(hr)) return hr;

        // Make Array
        SAFEARRAYBOUND sab{(ULONG)rv.size(), 0};
        SAFEARRAY* sa = SafeArrayCreate(VT_VARIANT, 1, &sab);

        VARIANT* rdata;
        SafeArrayAccessData(sa, (void**)&rdata);
        {
            int i = 0;
            while(i < sab.cElements){
                rdata[i] = rv[i].Detach();
                ++i;
            }
        }
        SafeArrayUnaccessData(sa);

        pVarResult->vt = (VT_ARRAY|VT_VARIANT);
        pVarResult->parray = sa;

        return S_OK;
    }

    HRESULT vbNow(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        SYSTEMTIME st;
        GetLocalTime(&st);
        double vt;
        SystemTimeToVariantTime(&st, &vt);

        pVarResult->vt = VT_DATE;
        pVarResult->date = vt;

        return S_OK;
    }

    HRESULT vbDate(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        SYSTEMTIME st;
        GetLocalTime(&st);
        double vt;
        SystemTimeToVariantTime(&st, &vt);

        pVarResult->vt = VT_DATE;
        pVarResult->date = std::floor(vt);

        return S_OK;
    }

    HRESULT vbTime(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        SYSTEMTIME st;
        GetLocalTime(&st);
        double vt;
        SystemTimeToVariantTime(&st, &vt);

        pVarResult->vt = VT_DATE;
        pVarResult->date = vt - std::floor(vt);

        return S_OK;
    }

    HRESULT vbYear(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_DATE, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        SYSTEMTIME st;
        VariantTimeToSystemTime(pv1->date, &st);

        pVarResult->vt = VT_I8;
        pVarResult->llVal = st.wYear;

        return S_OK;
    }

    HRESULT vbMonth(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_DATE, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        SYSTEMTIME st;
        VariantTimeToSystemTime(pv1->date, &st);

        pVarResult->vt = VT_I8;
        pVarResult->llVal = st.wMonth;

        return S_OK;
    }

    HRESULT vbDay(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_DATE, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        SYSTEMTIME st;
        VariantTimeToSystemTime(pv1->date, &st);

        pVarResult->vt = VT_I8;
        pVarResult->llVal = st.wDay;

        return S_OK;
    }

    HRESULT vbWeekday(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_DATE, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        SYSTEMTIME st;
        VariantTimeToSystemTime(pv1->date, &st);

        pVarResult->vt = VT_I8;
        pVarResult->llVal = st.wDayOfWeek+1;

        return S_OK;
    }

    HRESULT vbHour(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_DATE, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        SYSTEMTIME st;
        VariantTimeToSystemTime(pv1->date, &st);

        pVarResult->vt = VT_I8;
        pVarResult->llVal = st.wHour;

        return S_OK;
    }

    HRESULT vbMinute(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_DATE, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        SYSTEMTIME st;
        VariantTimeToSystemTime(pv1->date, &st);

        pVarResult->vt = VT_I8;
        pVarResult->llVal = st.wMinute;

        return S_OK;
    }

    HRESULT vbSecond(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_DATE, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        SYSTEMTIME st;
        VariantTimeToSystemTime(pv1->date, &st);

        pVarResult->vt = VT_I8;
        pVarResult->llVal = st.wSecond;

        return S_OK;
    }

    HRESULT vbDateAdd(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd3{ {{{VT_ERROR,0,0,0,{0}}}} };

        VARIANT* pv1 = GetArg(pDispParams, 0, &vd1);
        VARIANT* pv2 = GetArg(pDispParams, 1, &vd2);
        VARIANT* pv3 = GetArg(pDispParams, 2, &vd3);

        _variant_t v1, v2, v3;
        HRESULT hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_R8,   lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_DATE, lcid, true,  pExcepInfo))) return hr;
        if(pv3->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        long long n;
        double t = std::trunc(pv2->dblVal);
        if(!std::isfinite(t) || t < -2147483648.0 || 2147483647.0 < t){
            n = INT32_MIN; // matches vbscript.dll int32 truncation / indefinite behavior
        }else{
            n = (long long)(int32_t)t;
        }

        SYSTEMTIME st = {};
        if(!VariantTimeToSystemTime(pv3->date, &st)) return E_INVALIDARG;

        double vt = 0.0;
        istring s(pv1->bstrVal);
        if(s == L"yyyy" || s == L"q" || s == L"m"){
            long long addMonths = 0;
            if(s == L"yyyy"){
                if(n < -10000 || 10000 < n) return E_INVALIDARG;
                addMonths = n * 12;
            }else
            if(s == L"q"){
                if(n < -40000 || 40000 < n) return E_INVALIDARG;
                addMonths = n * 3;
            }else{
                if(n < -120000 || 120000 < n) return E_INVALIDARG;
                addMonths = n;
            }

            long long totalMonths = (long long)st.wYear * 12 + (st.wMonth - 1) + addMonths;
            long long newYear = totalMonths / 12;
            long long rem = totalMonths % 12;
            if(rem < 0){
                rem += 12;
                newYear -= 1;
            }
            int newMonth = (int)rem + 1;
            if(newYear < 100 || 9999 < newYear) return E_INVALIDARG;

            static const int dm[12] = { 31,28,31,30,31,30,31,31,30,31,30,31 };
            int maxDay = (newMonth == 2 && ((newYear % 4 == 0 && newYear % 100 != 0) || (newYear % 400 == 0)))
                ? 29
                : dm[newMonth - 1];

            st.wYear  = (WORD)newYear;
            st.wMonth = (WORD)newMonth;
            if(st.wDay > maxDay) st.wDay = (WORD)maxDay;

            if(!SystemTimeToVariantTime(&st, &vt)) return E_INVALIDARG;
        }else
        if(s == L"y" || s == L"d" || s == L"w" || s == L"ww" || s == L"h" || s == L"n" || s == L"s"){
            SYSTEMTIME stDate = {};
            stDate.wYear  = st.wYear;
            stDate.wMonth = st.wMonth;
            stDate.wDay   = st.wDay;
            double dateOnly = 0.0;
            if(!SystemTimeToVariantTime(&stDate, &dateOnly)) return E_INVALIDARG;

            long long dayNum   = (long long)std::llround(dateOnly);
            long long secOfDay = (long long)st.wHour * 3600 + (long long)st.wMinute * 60 + (long long)st.wSecond;

            if(s == L"y" || s == L"d" || s == L"w"){
                if(n < -4000000 || 4000000 < n) return E_INVALIDARG;
                dayNum += n;
            }else
            if(s == L"ww"){
                if(n < -600000 || 600000 < n) return E_INVALIDARG;
                dayNum += n * 7;
            }else
            if(s == L"h"){
                if(n < -100000000LL || 100000000LL < n) return E_INVALIDARG;
                secOfDay += n * 3600;
            }else
            if(s == L"n"){
                if(n < -6000000000LL || 6000000000LL < n) return E_INVALIDARG;
                secOfDay += n * 60;
            }else{
                if(n < -360000000000LL || 360000000000LL < n) return E_INVALIDARG;
                secOfDay += n;
            }

            long long carryDays = secOfDay / 86400;
            secOfDay %= 86400;
            if(secOfDay < 0){
                secOfDay += 86400;
                carryDays -= 1;
            }
            dayNum += carryDays;

            if(dayNum < -657434 || 2958465 < dayNum) return E_INVALIDARG;

            double frac = (double)secOfDay / 86400.0;
            vt = (dayNum >= 0) ? ((double)dayNum + frac) : ((double)dayNum - frac);
        }else{
            return E_INVALIDARG;
        }

        pVarResult->vt = VT_DATE;
        pVarResult->date = vt;

        return S_OK;
    }

    HRESULT vbDateDiff(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbDatePart(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbDateSerial(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbDateValue(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbTimeSerial(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbTimeValue(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbFormatCurrency(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbFormatDateTime(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbFormatNumber(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };
        _variant_t vd2{ {{{VT_I4   ,0,0,0,{-1}}}} };
        _variant_t vd3{ {{{VT_I4   ,0,0,0,{-2}}}} };
        _variant_t vd4{ {{{VT_I4   ,0,0,0,{-2}}}} };
        _variant_t vd5{ {{{VT_I4   ,0,0,0,{-2}}}} };

        VARIANT* pv1 = GetArg(pDispParams, 0, &vd1);
        VARIANT* pv2 = GetArg(pDispParams, 1, &vd2);
        VARIANT* pv3 = GetArg(pDispParams, 2, &vd3);
        VARIANT* pv4 = GetArg(pDispParams, 3, &vd4);
        VARIANT* pv5 = GetArg(pDispParams, 4, &vd5);

        _variant_t v1, v2, v3, v4, v5;
        HRESULT hr;
        if(FAILED(hr = ResolveByRefAndDefaultProp(pv1, v1, lcid, false, pExcepInfo))) return hr;
        if(pv1->vt == VT_DISPATCH || pv1->vt == (VT_BYREF|VT_DISPATCH)) return DISP_E_TYPEMISMATCH;
        if(pv1->vt == VT_ERROR) return E_INVALIDARG;
        if(pv1->vt == VT_NULL)  return DISP_E_TYPEMISMATCH;
        if(pv1->vt == VT_EMPTY){
            v1 = 0LL;
            pv1 = &v1;
        }

        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv2, v2, VT_I4, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv3, v3, VT_I4, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv4, v4, VT_I4, lcid, false, pExcepInfo))) return hr;
        if(FAILED(hr = ChangeArgTypeAndBSTRRegularize(pv5, v5, VT_I4, lcid, false, pExcepInfo))) return hr;

        BSTR r = NULL;
        hr = VarFormatNumber(pv1, (int)pv2->lVal, (int)pv3->lVal, (int)pv4->lVal, (int)pv5->lVal, 0, &r);
        if(SUCCEEDED(hr)){
            VariantInit(pVarResult);
            pVarResult->vt = VT_BSTR;
            pVarResult->bstrVal = r;
        }

        return hr;
    }

    HRESULT vbFormatPercent(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        return DBG_IMPLEMENT_HERE(L"", E_NOTIMPL);
    }

    HRESULT vbTimer(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        SYSTEMTIME st;
        GetLocalTime(&st);

        pVarResult->vt = VT_R8;
        pVarResult->dblVal = (double)((60*60)*st.wHour+(60)*st.wMinute+st.wSecond) + ((double)st.wMilliseconds/1000);

        return S_OK;
    }

    HRESULT vbEval(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, true, pExcepInfo);
        if(FAILED(hr)) return hr;
        if(pv1->vt == VT_NULL){
            pVarResult->vt = VT_NULL;
            return S_OK;
        }

        if(m_pProcessor){
            DISPPARAMS param = {
                pv1,
                nullptr,
                1,
                0,
            };
            return m_pProcessor->Invoke(DISPID_EVAL, IID_NULL, 0, DISPATCH_METHOD, &param, pVarResult, pExcepInfo, puArgErr);
        }

        return E_NOTIMPL;
    }

    HRESULT vbExecute(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(m_pProcessor){
            DISPPARAMS param = {
                pv1,
                nullptr,
                1,
                0,
            };
            return m_pProcessor->Invoke(DISPID_EXECUTE, IID_NULL, 0, DISPATCH_METHOD, &param, pVarResult, pExcepInfo, puArgErr);
        }

        return E_NOTIMPL;
    }

    HRESULT vbExecuteGlobal(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        _variant_t vd1{ {{{VT_ERROR,0,0,0,{0}}}} };

        int an = pDispParams->cArgs;
        VARIANT* pv1 = (0 <= an-1) ? &pDispParams->rgvarg[an-1] : &vd1;

        _variant_t v1;
        HRESULT hr = ChangeArgTypeAndBSTRRegularize(pv1, v1, VT_BSTR, lcid, false, pExcepInfo);
        if(FAILED(hr)) return hr;

        if(m_pProcessor){
            DISPPARAMS param = {
                pv1,
                nullptr,
                1,
                0,
            };
            return m_pProcessor->Invoke(DISPID_EXECUTEGLOBAL, IID_NULL, 0, DISPATCH_METHOD, &param, pVarResult, pExcepInfo, puArgErr);
        }

        return E_NOTIMPL;
    }
};

std::map<istring, DISPID> VBScript::s_disps_ids{
    {L"",                         0},
    // consts
    {L"vbUseSystem",              1},
    {L"vbUseSystemDayOfWeek",     2},
    {L"vbSunday",                 3},
    {L"vbMonday",                 4},
    {L"vbTuesday",                5},
    {L"vbWednesday",              6},
    {L"vbThursday",               7},
    {L"vbFriday",                 8},
    {L"vbSaturday",               9},
    {L"vbFirstJan1",             10},
    {L"vbFirstFourDays",         11},
    {L"vbFirstFullWeek",         12},
    {L"vbOKOnly",                13},
    {L"vbOKCancel",              14},
    {L"vbAbortRetryIgnore",      15},
    {L"vbYesNoCancel",           16},
    {L"vbYesNo",                 17},
    {L"vbRetryCancel",           18},
    {L"vbCritical",              19},
    {L"vbQuestion",              20},
    {L"vbExclamation",           21},
    {L"vbInformation",           22},
    {L"vbDefaultButton1",        23},
    {L"vbDefaultButton2",        24},
    {L"vbDefaultButton3",        25},
    {L"vbDefaultButton4",        26},
    {L"vbApplicationModal",      27},
    {L"vbSystemModal",           28},
    {L"vbOK",                    29},
    {L"vbCancel",                30},
    {L"vbAbort",                 31},
    {L"vbRetry",                 32},
    {L"vbIgnore",                33},
    {L"vbYes",                   34},
    {L"vbNo",                    35},
    {L"vbEmpty",                 36},
    {L"vbNull",                  37},
    {L"vbInteger",               38},
    {L"vbLong",                  39},
    {L"vbSingle",                40},
    {L"vbDouble",                41},
    {L"vbCurrency",              42},
    {L"vbDate",                  43},
    {L"vbString",                44},
    {L"vbObject",                45},
    {L"vbError",                 46},
    {L"vbBoolean",               47},
    {L"vbVariant",               48},
    {L"vbDataObject",            49},
    {L"vbDecimal",               50},
    {L"vbByte",                  51},
    {L"vbArray",                 52},
    {L"vbTrue",                  53},
    {L"vbFalse",                 54},
    {L"vbUseDefault",            55},
    {L"vbBinaryCompare",         56},
    {L"vbTextCompare",           57},
    {L"vbDatabaseCompare",       58},
    {L"vbGeneralDate",           59},
    {L"vbLongDate",              60},
    {L"vbShortDate",             61},
    {L"vbLongTime",              62},
    {L"vbShortTime",             63},
    {L"vbObjectError",           64},
    {L"vbBlack",                 65},
    {L"vbBlue",                  66},
    {L"vbCyan",                  67},
    {L"vbGreen",                 68},
    {L"vbMagenta",               69},
    {L"vbRed",                   70},
    {L"vbWhite",                 71},
    {L"vbYellow",                72},
    {L"vbCr",                    73},
    {L"vbCrLf",                  74},
    {L"vbNewLine",               75},
    {L"vbFormFeed",              76},
    {L"vbLf",                    77},
    {L"vbNullChar",              78},
    {L"vbNullString",            79},
    {L"vbTab",                   80},
    {L"vbVerticalTab",           81},
    {L"vbMsgBoxHelpButton",      82},
    {L"VbMsgBoxSetForeground",   83},
    {L"vbMsgBoxRight",           84},
    {L"vbMsgBoxRtlReading",      85},
    // functions
    {L"CreateObject",            86},
    {L"GetObject",               87},
    {L"TypeName",                88},
    {L"VarDump",                 89},
    {L"VarType",                 90},
    {L"IsArray",                 91},
    {L"IsObject",                92},
    {L"IsEmpty",                 93},
    {L"IsNull",                  94},
    {L"IsDate",                  95},
    {L"IsNumeric",               96},
    {L"CBool",                   97},
    {L"CByte",                   98},
    {L"CCur",                    99},
    {L"CDate",                  100},
    {L"CDbl",                   101},
    {L"CInt",                   102},
    {L"CLng",                   103},
    {L"CLnglng",                104},
    {L"CSng",                   105},
    {L"CStr",                   106},
    {L"LBound",                 107},
    {L"UBound",                 108},
    {L"Array",                  109},
    {L"Randomize",              110},
    {L"Rnd",                    111},
    {L"Int",                    112},
    {L"Fix",                    113},
    {L"Round",                  114},
    {L"Sgn",                    115},
    {L"Abs",                    116},
    {L"Sqr",                    117},
    {L"Sin",                    118},
    {L"Cos",                    119},
    {L"Tan",                    120},
    {L"Atn",                    121},
    {L"Log",                    122},
    {L"Exp",                    123},
    {L"Len",                    124},
    {L"Left",                   125},
    {L"Right",                  126},
    {L"Mid",                    127},
    {L"LCase",                  128},
    {L"UCase",                  129},
    {L"LTrim",                  130},
    {L"RTrim",                  131},
    {L"Trim",                   132},
    {L"InStr",                  133},
    {L"InStrRev",               134},
    {L"StrComp",                135},
    {L"Replace",                136},
    {L"StrReverse",             137},
    {L"String",                 138},
    {L"Space",                  139},
    {L"Chr",                    140},
    {L"ChrW",                   141},
    {L"Asc",                    142},
    {L"AscW",                   143},
    {L"Oct",                    144},
    {L"Hex",                    145},
    {L"Join",                   146},
    {L"Split",                  147},
    {L"Filter",                 148},
    {L"Now",                    149},
    {L"Date",                   150},
    {L"Time",                   151},
    {L"Year",                   152},
    {L"Month",                  153},
    {L"Day",                    154},
    {L"Weekday",                155},
    {L"Hour",                   156},
    {L"Minute",                 157},
    {L"Second",                 158},
    {L"Timer",                  159},
    {L"DateAdd",                160},
    {L"DateDiff",               161},
    {L"DatePart",               162},
    {L"DateSerial",             163},
    {L"DateValue",              164},
    {L"TimeSerial",             165},
    {L"TimeValue",              166},
    {L"FormatCurrency",         167},
    {L"FormatDateTime",         168},
    {L"FormatNumber",           169},
    {L"FormatPercent",          170},
    {L"Eval",                   171},
    {L"Execute",                172},
    {L"ExecuteGlobal",          173},
};
int VBScript::s_disps_n = 174;

std::vector<VBScript::invoke_t> VBScript::s_invokes{
    &VBScript::_, // ""
    //[ consts ]
    nullptr, // vbUseSystem
    nullptr, // vbUseSystemDayOfWeek
    nullptr, // vbSunday
    nullptr, // vbMonday
    nullptr, // vbTuesday
    nullptr, // vbWednesday
    nullptr, // vbThursday
    nullptr, // vbFriday
    nullptr, // vbSaturday
    nullptr, // vbFirstJan1
    nullptr, // vbFirstFourDays
    nullptr, // vbFirstFullWeek
    nullptr, // vbOKOnly
    nullptr, // vbOKCancel
    nullptr, // vbAbortRetryIgnore
    nullptr, // vbYesNoCancel
    nullptr, // vbYesNo
    nullptr, // vbRetryCancel
    nullptr, // vbCritical
    nullptr, // vbQuestion
    nullptr, // vbExclamation
    nullptr, // vbInformation
    nullptr, // vbDefaultButton1
    nullptr, // vbDefaultButton2
    nullptr, // vbDefaultButton3
    nullptr, // vbDefaultButton4
    nullptr, // vbApplicationModal
    nullptr, // vbSystemModal
    nullptr, // vbOK
    nullptr, // vbCancel
    nullptr, // vbAbort
    nullptr, // vbRetry
    nullptr, // vbIgnore
    nullptr, // vbYes
    nullptr, // vbNo
    nullptr, // vbEmpty
    nullptr, // vbNull
    nullptr, // vbInteger
    nullptr, // vbLong
    nullptr, // vbSingle
    nullptr, // vbDouble
    nullptr, // vbCurrency
    nullptr, // vbDate
    nullptr, // vbString
    nullptr, // vbObject
    nullptr, // vbError
    nullptr, // vbBoolean
    nullptr, // vbVariant
    nullptr, // vbDataObject
    nullptr, // vbDecimal
    nullptr, // vbByte
    nullptr, // vbArray
    nullptr, // vbTrue
    nullptr, // vbFalse
    nullptr, // vbUseDefault
    nullptr, // vbBinaryCompare
    nullptr, // vbTextCompare
    nullptr, // vbDatabaseCompare
    nullptr, // vbGeneralDate
    nullptr, // vbLongDate
    nullptr, // vbShortDate
    nullptr, // vbLongTime
    nullptr, // vbShortTime
    nullptr, // vbObjectError
    nullptr, // vbBlack
    nullptr, // vbBlue
    nullptr, // vbCyan
    nullptr, // vbGreen
    nullptr, // vbMagenta
    nullptr, // vbRed
    nullptr, // vbWhite
    nullptr, // vbYellow
    nullptr, // vbCr
    nullptr, // vbCrLf
    nullptr, // vbNewLine
    nullptr, // vbFormFeed
    nullptr, // vbLf
    nullptr, // vbNullChar
    nullptr, // vbNullString
    nullptr, // vbTab
    nullptr, // vbVerticalTab
    nullptr, // vbMsgBoxHelpButton
    nullptr, // VbMsgBoxSetForeground
    nullptr, // vbMsgBoxRight
    nullptr, // vbMsgBoxRtlReading
    //[ functions ]
    &VBScript::vbCreateObject  ,
    &VBScript::vbGetObject     ,
    &VBScript::vbTypeName      ,
    &VBScript::vbVarDump       ,
    &VBScript::vbVarType       ,
    &VBScript::vbIsArray       ,
    &VBScript::vbIsObject      ,
    &VBScript::vbIsEmpty       ,
    &VBScript::vbIsNull        ,
    &VBScript::vbIsDate        ,
    &VBScript::vbIsNumeric     ,
    &VBScript::vbCBool         ,
    &VBScript::vbCByte         ,
    &VBScript::vbCCur          ,
    &VBScript::vbCDate         ,
    &VBScript::vbCDbl          ,
    &VBScript::vbCInt          ,
    &VBScript::vbCLng          ,
    &VBScript::vbCLnglng       ,
    &VBScript::vbCSng          ,
    &VBScript::vbCStr          ,
    &VBScript::vbLBound        ,
    &VBScript::vbUBound        ,
    &VBScript::vbArray         ,
    &VBScript::vbRandomize     ,
    &VBScript::vbRnd           ,
    &VBScript::vbInt           ,
    &VBScript::vbFix           ,
    &VBScript::vbRound         ,
    &VBScript::vbSgn           ,
    &VBScript::vbAbs           ,
    &VBScript::vbSqr           ,
    &VBScript::vbSin           ,
    &VBScript::vbCos           ,
    &VBScript::vbTan           ,
    &VBScript::vbAtn           ,
    &VBScript::vbLog           ,
    &VBScript::vbExp           ,
    &VBScript::vbLen           ,
    &VBScript::vbLeft          ,
    &VBScript::vbRight         ,
    &VBScript::vbMid           ,
    &VBScript::vbLCase         ,
    &VBScript::vbUCase         ,
    &VBScript::vbLTrim         ,
    &VBScript::vbRTrim         ,
    &VBScript::vbTrim          ,
    &VBScript::vbInStr         ,
    &VBScript::vbInStrRev      ,
    &VBScript::vbStrComp       ,
    &VBScript::vbReplace       ,
    &VBScript::vbStrReverse    ,
    &VBScript::vbString        ,
    &VBScript::vbSpace         ,
    &VBScript::vbChr           ,
    &VBScript::vbChrW          ,
    &VBScript::vbAsc           ,
    &VBScript::vbAscW          ,
    &VBScript::vbOct           ,
    &VBScript::vbHex           ,
    &VBScript::vbJoin          ,
    &VBScript::vbSplit         ,
    &VBScript::vbFilter        ,
    &VBScript::vbNow           ,
    &VBScript::vbDate          ,
    &VBScript::vbTime          ,
    &VBScript::vbYear          ,
    &VBScript::vbMonth         ,
    &VBScript::vbDay           ,
    &VBScript::vbWeekday       ,
    &VBScript::vbHour          ,
    &VBScript::vbMinute        ,
    &VBScript::vbSecond        ,
    &VBScript::vbTimer         ,
    &VBScript::vbDateAdd       ,
    &VBScript::vbDateDiff      ,
    &VBScript::vbDatePart      ,
    &VBScript::vbDateSerial    ,
    &VBScript::vbDateValue     ,
    &VBScript::vbTimeSerial    ,
    &VBScript::vbTimeValue     ,
    &VBScript::vbFormatCurrency,
    &VBScript::vbFormatDateTime,
    &VBScript::vbFormatNumber  ,
    &VBScript::vbFormatPercent ,
    &VBScript::vbEval          ,
    &VBScript::vbExecute       ,
    &VBScript::vbExecuteGlobal ,
};

std::vector<_variant_t> VBScript::s_disps{
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} },
    // consts
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbUseSystem
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbUseSystemDayOfWeek
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)1}}}} }                            , // vbSunday
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)2}}}} }                            , // vbMonday
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)3}}}} }                            , // vbTuesday
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)4}}}} }                            , // vbWednesday
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)5}}}} }                            , // vbThursday
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)6}}}} }                            , // vbFriday
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)7}}}} }                            , // vbSaturday
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)1}}}} }                            , // vbFirstJan1
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)2}}}} }                            , // vbFirstFourDays
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)3}}}} }                            , // vbFirstFullWeek
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbOKOnly
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)1}}}} }                            , // vbOKCancel
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)2}}}} }                            , // vbAbortRetryIgnore
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)3}}}} }                            , // vbYesNoCancel
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)4}}}} }                            , // vbYesNo
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)5}}}} }                            , // vbRetryCancel
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)16}}}} }                           , // vbCritical
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)32}}}} }                           , // vbQuestion
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)48}}}} }                           , // vbExclamation
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)64}}}} }                           , // vbInformation
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbDefaultButton1
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)256}}}} }                          , // vbDefaultButton2
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)512}}}} }                          , // vbDefaultButton3
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)768}}}} }                          , // vbDefaultButton4
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbApplicationModal
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)4096}}}} }                         , // vbSystemModal
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)1}}}} }                            , // vbOK
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)2}}}} }                            , // vbCancel
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)3}}}} }                            , // vbAbort
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)4}}}} }                            , // vbRetry
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)5}}}} }                            , // vbIgnore
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)6}}}} }                            , // vbYes
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)7}}}} }                            , // vbNo
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbEmpty
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)1}}}} }                            , // vbNull
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)2}}}} }                            , // vbInteger
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)3}}}} }                            , // vbLong
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)4}}}} }                            , // vbSingle
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)5}}}} }                            , // vbDouble
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)6}}}} }                            , // vbCurrency
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)7}}}} }                            , // vbDate
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)8}}}} }                            , // vbString
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)9}}}} }                            , // vbObject
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)10}}}} }                           , // vbError
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)11}}}} }                           , // vbBoolean
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)12}}}} }                           , // vbVariant
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)13}}}} }                           , // vbDataObject
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)14}}}} }                           , // vbDecimal
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)17}}}} }                           , // vbByte
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x2000}}}} }                       , // vbArray
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)-1}}}} }                           , // vbTrue
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbFalse
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)-2}}}} }                           , // vbUseDefault
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbBinaryCompare
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)1}}}} }                            , // vbTextCompare
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)2}}}} }                            , // vbDatabaseCompare
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0}}}} }                            , // vbGeneralDate
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)1}}}} }                            , // vbLongDate
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)2}}}} }                            , // vbShortDate
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)3}}}} }                            , // vbLongTime
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)4}}}} }                            , // vbShortTime
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)(long)0x80040000}}}} }             , // vbObjectError
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x000000}}}} }                     , // vbBlack
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0xFF0000}}}} }                     , // vbBlue
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0xFFFF00}}}} }                     , // vbCyan
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x00FF00}}}} }                     , // vbGreen
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0xFF00FF}}}} }                     , // vbMagenta
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x0000FF}}}} }                     , // vbRed
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0xFFFFFF}}}} }                     , // vbWhite
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x00FFFF}}}} }                     , // vbYellow
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L"\x0D")}}}} }      , // vbCr
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L"\x0D\x0A")}}}} }  , // VbCrLf
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L"\x0D\x0A")}}}} }  , // vbNewLine
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L"\x0C")}}}} }      , // vbFormFeed
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L"\x0A")}}}} }      , // vbLf
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocStringLen(L"\x00", 1)}}}} }, // vbNullChar
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(nullptr)}}}} }      , // vbNullString
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L"\x09")}}}} }      , // vbTab
    _variant_t{ {{{VT_BSTR,0,0,0,{(long long)SysAllocString(L"\x0b")}}}} }      , // vbVerticalTab
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x004000}}}} }                     , // vbMsgBoxHelpButton
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x010000}}}} }                     , // vbMsgBoxSetForeground
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x080000}}}} }                     , // vbMsgBoxRight
    _variant_t{ {{{VT_I8  ,0,0,0,{(long long)0x100000}}}} }                     , // vbMsgBoxRtlReading
    // functions
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CreateObject
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // GetObject
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // TypeName
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // VarDump
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // VarType
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // IsArray
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // IsObject
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // IsEmpty
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // IsNull
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // IsDate
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // IsNumeric
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CBool
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CByte
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CCur
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CDate
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CDbl
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CInt
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CLng
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CLnglng
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CSng
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // CStr
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // LBound
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // UBound
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Array
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Randomize
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Rnd
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Int
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Fix
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Round
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Sgn
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Abs
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Sqr
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Sin
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Cos
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Tan
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Atn
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Log
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Exp
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Len
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Left
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Right
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Mid
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // LCase
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // UCase
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // LTrim
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // RTrim
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Trim
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // InStr
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // InStrRev
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // StrComp
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Replace
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // StrReverse
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // String
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Space
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Chr
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // ChrW
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Asc
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // AscW
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Oct
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Hex
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Join
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Split
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Filter
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Now
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Date
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Time
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Year
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Month
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Day
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Weekday
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Hour
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Minute
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Second
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Timer
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // DateAdd
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // DateDiff
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // DatePart
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // DateSerial
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // DateValue
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // TimeSerial
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // TimeValue
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // FormatCurrency
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // FormatDateTime
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // FormatNumber
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // FormatPercent
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Eval
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // Execute
    _variant_t{ {{{VT_ERROR,0,0,0,{}}}} }, // ExecuteGlobal
};









SCODE ToScriptSCode(const Error* err){
    if(FAILED(err->scode)) return err->scode;

    WORD code = err->wCode ? err->wCode : (err->scode ? (WORD)err->scode : 1002);

    return MAKE_HRESULT(SEVERITY_ERROR, FACILITY_CONTROL, code);
}



class OBModule :
    public IDispatch,
    public ITypeInfo,
    public ITypeComp{
private:
    volatile LONG       m_refc   = 1;

public:
    IActiveScriptSite* m_pSite;

    VBScript    m_sub_vbs;
    CProcessor* m_sub_pPrcs;

    OBModule(IActiveScriptSite* site)
        : m_pSite(site)
        , m_sub_pPrcs(NULL)
    {
        if(m_pSite) m_pSite->AddRef();
    }

    ~OBModule(){
        Close();
    }

    void Close(){
        if(m_pSite){
            m_pSite->Release();
            m_pSite = nullptr;
        }
        if(m_sub_pPrcs){
            m_sub_pPrcs->Release();
            m_sub_pPrcs = nullptr;
        }
        m_sub_vbs.Clear();
    }

// IDispatch
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject){
        if(!ppvObject) return E_POINTER;

        if(::IsEqualGUID(riid, IID_ITypeInfo)){
            *ppvObject = (ITypeInfo*)this;
        }else
        if(::IsEqualGUID(riid, IID_ITypeComp)){
            *ppvObject = (ITypeComp*)this;
        }else
        if(::IsEqualGUID(riid, IID_IUnknown)){
            *ppvObject = (IDispatch*)this;
        }else
        if(::IsEqualGUID(riid, IID_IDispatch)){
            *ppvObject = (IDispatch*)this;
        }else{
            return E_NOINTERFACE;
        }

        this->AddRef();
        return S_OK;
    }
    ULONG STDMETHODCALLTYPE AddRef(){ return InterlockedIncrement(&m_refc); }
    ULONG STDMETHODCALLTYPE Release(){ LONG refc = InterlockedDecrement(&m_refc); if(!refc){ delete this; return 0; } return refc; }

    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT *pctinfo){
        *pctinfo = 1;
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT iTInfo, LCID lcid, ITypeInfo **ppTInfo){
        if(iTInfo == 0){
            (*ppTInfo = this)->AddRef();
            return S_OK;
        }

        return E_INVALIDARG;
    }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID riid, LPOLESTR *rgszNames, UINT cNames, LCID lcid, DISPID *rgDispId){
        if(m_sub_pPrcs){
            return m_sub_pPrcs->GetIDsOfNames(riid, rgszNames, cNames, lcid, rgDispId);
        }else
        {
            return DISP_E_UNKNOWNNAME;
        }
    }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(m_sub_pPrcs){
            m_sub_pPrcs->m_err.Attach(new Error());

            HRESULT hr = m_sub_pPrcs->Invoke(dispIdMember, riid, lcid, wFlags, pDispParams, pVarResult, pExcepInfo, puArgErr);

            if(FAILED(hr)){
                ActiveScriptError* perr = new ActiveScriptError(
                    L"openvbs",
                    m_sub_pPrcs->m_err->bstrDescription,
                    ToScriptSCode(m_sub_pPrcs->m_err),
                    m_sub_pPrcs->m_err->dwHelpContext,
                    -1,
                    nullptr
                );
                m_pSite->OnScriptError(perr);
                perr->Release();

                hr = SCRIPT_E_REPORTED;
            }

            return hr;
        }else
        {
            return DISP_E_MEMBERNOTFOUND;
        }
    }

// ITypeInfo
    HRESULT STDMETHODCALLTYPE GetTypeAttr(TYPEATTR** ppTypeAttr){
        std::vector<CProcessor::proc_info_t> procs;
        if(m_sub_pPrcs) m_sub_pPrcs->GetProcedures(procs);

        TYPEATTR* ta = new TYPEATTR();
        ta->typekind = TKIND_DISPATCH;
        ta->cFuncs = (WORD)procs.size();
        ta->memidConstructor = MEMBERID_NIL;
        ta->memidDestructor = MEMBERID_NIL;
        *ppTypeAttr = ta;
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetTypeComp(ITypeComp** ppTComp){
        *ppTComp = (ITypeComp*)this;
        this->AddRef();
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetFuncDesc(UINT index, FUNCDESC** ppFuncDesc){
        std::vector<CProcessor::proc_info_t> procs;
        if(m_sub_pPrcs) m_sub_pPrcs->GetProcedures(procs);

        if(procs.size() <= index) return TYPE_E_ELEMENTNOTFOUND;

        FUNCDESC* fd = new FUNCDESC();{
            fd->memid = procs[index].memid;
            fd->funckind = FUNC_DISPATCH;
            fd->invkind = INVOKE_FUNC;
            fd->callconv = CC_STDCALL;
            fd->cParams = (SHORT)procs[index].numArgs;
            fd->cParamsOpt = 0;
            fd->elemdescFunc.tdesc.vt = procs[index].hasReturn ? VT_VARIANT : VT_VOID;
        }

        *ppFuncDesc = fd;

        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetVarDesc(UINT, VARDESC**){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetNames(MEMBERID memid, BSTR* rgBstrNames, UINT cMaxNames, UINT* pcNames){
        *pcNames = 0;
        std::vector<CProcessor::proc_info_t> procs;
        if(m_sub_pPrcs) m_sub_pPrcs->GetProcedures(procs);

        auto i = procs.begin();
        while(i != procs.end()){
            if(i->memid == memid){
                if(1 <= cMaxNames){
                    rgBstrNames[0] = SysAllocString(i->name.c_str());
                    *pcNames = 1;
                }
                return S_OK;
            }
            ++i;
        }
        return TYPE_E_ELEMENTNOTFOUND;
    }
    HRESULT STDMETHODCALLTYPE GetRefTypeOfImplType(UINT, HREFTYPE*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetImplTypeFlags(UINT, INT*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(LPOLESTR*, UINT, MEMBERID*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE Invoke(PVOID, MEMBERID, WORD, DISPPARAMS*, VARIANT*, EXCEPINFO*, UINT*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetDocumentation(MEMBERID, BSTR*, BSTR*, DWORD*, BSTR*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetDllEntry(MEMBERID, INVOKEKIND, BSTR*, BSTR*, WORD*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetRefTypeInfo(HREFTYPE, ITypeInfo**){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE AddressOfMember(MEMBERID, INVOKEKIND, PVOID*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE CreateInstance(IUnknown*, REFIID, PVOID*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetMops(MEMBERID, BSTR*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetContainingTypeLib(ITypeLib**, UINT*){ return E_NOTIMPL; }
    void STDMETHODCALLTYPE ReleaseTypeAttr(TYPEATTR* pTypeAttr){ delete pTypeAttr; }
    void STDMETHODCALLTYPE ReleaseFuncDesc(FUNCDESC* pFuncDesc){ delete pFuncDesc; }
    void STDMETHODCALLTYPE ReleaseVarDesc(VARDESC*){}

// ITypeComp
    HRESULT STDMETHODCALLTYPE Bind(LPOLESTR szName, ULONG lHashVal, WORD wFlags, ITypeInfo** ppTInfo, DESCKIND* pDescKind, BINDPTR* pBindPtr){
        if(ppTInfo)   *ppTInfo = nullptr;
        if(pDescKind) *pDescKind = DESCKIND_NONE;
        if(pBindPtr)  pBindPtr->lpfuncdesc = nullptr;
        if(wFlags != 0 && !(wFlags & INVOKE_FUNC)) return S_OK;

        std::vector<CProcessor::proc_info_t> procs;
        if(m_sub_pPrcs) m_sub_pPrcs->GetProcedures(procs);

        istring key(szName);
        auto i = procs.begin();
        while(i != procs.end()){
            if(i->name == key){
                if(pBindPtr){
                    FUNCDESC* fd = new FUNCDESC();{
                        fd->memid = i->memid;
                        fd->funckind = FUNC_DISPATCH;
                        fd->invkind = INVOKE_FUNC;
                        fd->callconv = CC_STDCALL;
                        fd->cParams = (SHORT)i->numArgs;
                        fd->cParamsOpt = 0;
                        fd->elemdescFunc.tdesc.vt = i->hasReturn ? VT_VARIANT : VT_VOID;
                    }
                    pBindPtr->lpfuncdesc = fd;
                }
                if(pDescKind) *pDescKind = DESCKIND_FUNCDESC;
                if(ppTInfo){  *ppTInfo = (ITypeInfo*)this; this->AddRef(); }
                return S_OK;
            }
            ++i;
        }
        return S_OK; // same as vbscript.dll with DESCKIND_NONE
    }
    HRESULT STDMETHODCALLTYPE BindType(LPOLESTR, ULONG, ITypeInfo**, ITypeComp**){ return E_NOTIMPL; }
};



class OBScript : public IDispatch,
    public IActiveScriptParse,
    public IActiveScript,
    public IObjectSafety,
    public ITypeInfo,
    public ITypeComp{
private:
    volatile LONG       m_refc   = 1;

    IActiveScriptSite* m_pSite = nullptr;
    SCRIPTSTATE        m_ss = SCRIPTSTATE_UNINITIALIZED;

    VBScript    m_vbs;
    CExtension  m_ext;
    CProcessor* m_pPrcs = nullptr;

    std::map<istring, _disp_ptr_t> m_modules;

    bool m_stop = false;

private:
    void ReleaseGlobalAndClearModules(){
        //NEEDED: each OBModule::Close(). the Site may hold a module, the module has the m_pPrcs as m_global(weak)
        auto i = m_modules.begin();
        while(i != m_modules.end()){
            ((OBModule*)(IDispatch*)i->second)->Close();
            ++i;
        }
        m_modules.clear();
    }

public:
    OBScript(){
DEBUG("%s\n", __func__)
    }
    ~OBScript(){
DEBUG("%s\n", __func__)
        ReleaseGlobalAndClearModules();//NEEDED: above m_pPrcs
        if(m_pSite) m_pSite->Release();
        if(m_pPrcs) m_pPrcs->Release();
    }

// IActiveScriptParse
    HRESULT STDMETHODCALLTYPE InitNew(void
    ){
DEBUG("%s\n", __func__)
        return S_OK;
    }
    
    HRESULT STDMETHODCALLTYPE AddScriptlet( 
        /* [in] */ __RPC__in LPCOLESTR pstrDefaultName,
        /* [in] */ __RPC__in LPCOLESTR pstrCode,
        /* [in] */ __RPC__in LPCOLESTR pstrItemName,
        /* [in] */ __RPC__in LPCOLESTR pstrSubItemName,
        /* [in] */ __RPC__in LPCOLESTR pstrEventName,
        /* [in] */ __RPC__in LPCOLESTR pstrDelimiter,
#ifdef _WIN64
        /* [in] */ DWORDLONG dwSourceContextCookie,
#else
        /* [in] */ DWORD     dwSourceContextCookie,
#endif
        /* [in] */ ULONG ulStartingLineNumber,
        /* [in] */ DWORD dwFlags,
        /* [out] */ __RPC__deref_out_opt BSTR *pbstrName,
        /* [out] */ __RPC__out EXCEPINFO *pexcepinfo
    ){
DEBUG("%s: %ls\n", __func__, pstrCode)
        return E_NOTIMPL;
    }
    
    HRESULT STDMETHODCALLTYPE ParseScriptText( 
        /* [in] */ __RPC__in LPCOLESTR pstrCode,
        /* [in] */ __RPC__in LPCOLESTR pstrItemName,
        /* [in] */ __RPC__in_opt IUnknown *punkContext,
        /* [in] */ __RPC__in LPCOLESTR pstrDelimiter,
#ifdef _WIN64
        /* [in] */ DWORDLONG dwSourceContextCookie,
#else
        /* [in] */ DWORD     dwSourceContextCookie,
#endif
        /* [in] */ ULONG ulStartingLineNumber,
        /* [in] */ DWORD dwFlags,
        /* [out] */ __RPC__out VARIANT *pvarResult,
        /* [out] */ __RPC__out EXCEPINFO *pexcepinfo
    ){
DEBUG("%s: %ls\n", __func__, pstrCode)
        HRESULT hr = E_FAIL;

        if(dwFlags & SCRIPTTEXT_ISEXPRESSION){
            CProcessor* pPrcs = m_pPrcs;
            if(pstrItemName){
                auto found = m_modules.find(pstrItemName);
                pPrcs = (found != m_modules.end()) ? ((OBModule*)(IDispatch*)found->second)->m_sub_pPrcs : nullptr;
            }

            if(!pPrcs) return E_FAIL;
            
            if(pvarResult) VariantInit(pvarResult);

            BSTR bstrExpr = SysAllocString(pstrCode);
            VARIANT arg = {};{
                arg.vt      = VT_BSTR;
                arg.bstrVal = bstrExpr;
            };
            DISPPARAMS dp = { &arg, nullptr, 1, 0 };
            pPrcs->m_err.Attach(new Error());
            HRESULT hr = pPrcs->Invoke(DISPID_EVAL, IID_NULL, 0, DISPATCH_METHOD, &dp, pvarResult, pexcepinfo, nullptr);
            if(FAILED(hr)){
                ActiveScriptError* perr = new ActiveScriptError(
                    L"openvbs",
                    pPrcs->m_err->bstrDescription,
                    ToScriptSCode(pPrcs->m_err),
                    (ulStartingLineNumber > 0 ? ulStartingLineNumber - 1 : 0) + pPrcs->m_err->dwHelpContext,
                    -1,
                    nullptr
                );
                m_pSite->OnScriptError(perr);
                perr->Release();

                hr = SCRIPT_E_REPORTED;
            }
            SysFreeString(bstrExpr);

            return hr;
        }

        wchar_t* buf = (wchar_t*)malloc( sizeof(wchar_t) * (wcslen(pstrCode)+1) );

        int i=0, j=0;
        while(pstrCode[j]){
            if(pstrCode[j] == '\r'){
                ++j;
            }else{
                buf[i] = pstrCode[j];
                ++i; ++j;
            }
        }
        buf[i] = '\0';

        const wchar_t* code = buf;

        _prog_ptr_t prog(new CProgram(code), false);

        size_t errline;
        if(!prog->isReady(errline)){
            ActiveScriptError* perr = new ActiveScriptError(
                L"openvbs",
                L"parse error",
                E_INVALIDARG,
                ulStartingLineNumber + errline,
                -1,
                L"..."
            );
            m_pSite->OnScriptError(perr);
            perr->Release();

            hr = SCRIPT_E_REPORTED;
        }else{
            if(pstrItemName){
                auto found = m_modules.find(pstrItemName);
                if(found != m_modules.end()){
                    OBModule* module = (OBModule*)(IDispatch*)found->second;
                    if(!module->m_sub_pPrcs){
                        if(!m_pPrcs){
                            const wchar_t* empty = L"";
                            _prog_ptr_t emptyProg(new CProgram(empty), false);
                            m_pPrcs = new CProcessor(emptyProg, &m_vbs, &m_ext, &m_stop);
                            m_vbs.m_pProcessor = m_pPrcs;
                            (*m_pPrcs)();
                        }

                        const wchar_t* empty = L"";
                        _prog_ptr_t emptyProg(new CProgram(empty), false);
                        module->m_sub_vbs.m_pProcessor = module->m_sub_pPrcs = new CProcessor(emptyProg, &module->m_sub_vbs, &m_ext, &m_stop, m_pPrcs);
                        (*module->m_sub_pPrcs)();
                    }

                    module->m_sub_pPrcs->m_err.Attach(new Error());

                    hr = (*module->m_sub_pPrcs += prog);

                    if(FAILED(hr)){
                        ActiveScriptError* perr = new ActiveScriptError(
                            L"openvbs",
                            module->m_sub_pPrcs->m_err->bstrDescription,
                            ToScriptSCode(module->m_sub_pPrcs->m_err),
                            (ulStartingLineNumber > 0 ? ulStartingLineNumber - 1 : 0) + module->m_sub_pPrcs->m_err->dwHelpContext,
                            -1,
                            nullptr
                        );
                        m_pSite->OnScriptError(perr);
                        perr->Release();

                        hr = SCRIPT_E_REPORTED;
                    }
                }else{
                    hr = E_INVALIDARG;
                }
            }else{
                if(m_pPrcs){
                    m_pPrcs->m_err.Attach(new Error());

                    hr = (*m_pPrcs += prog);

                    if(FAILED(hr)){
                        ActiveScriptError* perr = new ActiveScriptError(
                            L"openvbs",
                            m_pPrcs->m_err->bstrDescription,
                            ToScriptSCode(m_pPrcs->m_err),
                            (ulStartingLineNumber > 0 ? ulStartingLineNumber - 1 : 0) + m_pPrcs->m_err->dwHelpContext,
                            -1,
                            nullptr
                        );
                        m_pSite->OnScriptError(perr);
                        perr->Release();

                        hr = SCRIPT_E_REPORTED;
                    }
                }else{
                    m_pPrcs = new CProcessor(prog, &m_vbs, &m_ext, &m_stop);
                    m_vbs.m_pProcessor = m_pPrcs;
                    hr = S_OK;
                }
            }
        }

        free(buf);

        return hr;
    }

// IActiveScript
    HRESULT STDMETHODCALLTYPE SetScriptSite( 
        /* [in] */ __RPC__in_opt IActiveScriptSite *pass
    ){
DEBUG("%s\n", __func__)
        if(!pass) return E_POINTER;

        if(m_pSite){
            m_pSite->Release();
        }
        (m_pSite = pass)->AddRef();
        return S_OK;
    }
    
    HRESULT STDMETHODCALLTYPE GetScriptSite( 
        /* [in] */ __RPC__in REFIID riid,
        /* [iid_is][out] */ __RPC__deref_out_opt void **ppvObject
    ){
DEBUG("%s\n", __func__)
        return E_NOTIMPL;
    }
    
    HRESULT STDMETHODCALLTYPE SetScriptState( 
        /* [in] */ SCRIPTSTATE ss
    ){
        if(ss == SCRIPTSTATE_INITIALIZED){
            // AddNamedItem has been called
            ReleaseGlobalAndClearModules();//NEEDED: above m_pPrcs

            if(m_pPrcs){
                m_pPrcs->Release(); m_pPrcs = nullptr;
                m_ext.clear();
                m_vbs.Clear();
                m_stop = false;
            }
        }else
        if(ss == SCRIPTSTATE_STARTED || ss == SCRIPTSTATE_CONNECTED){
            // Obtain context objects
            auto i = m_ext.begin();
            while( i != m_ext.end() ){
                IUnknown* p = nullptr;
                if( (i->second.vt == VT_DISPATCH && i->second.pdispVal == nullptr) && SUCCEEDED(m_pSite->GetItemInfo(i->first.c_str(), SCRIPTINFO_IUNKNOWN, &p, nullptr)) ){
                    IDispatch* pd = nullptr;
                    if( SUCCEEDED(p->QueryInterface(IID_IDispatch, (void**)&pd)) ){
                        m_ext[i->first.c_str()] = (IDispatch*)pd;
                        pd->Release();
                    }
                    p->Release();
                }
                ++i;
            }

            // Start this script
            if(!m_pPrcs){
                const wchar_t* empty = L"";
                _prog_ptr_t emptyProg(new CProgram(empty), false);
                m_pPrcs = new CProcessor(emptyProg, &m_vbs, &m_ext, &m_stop);
                m_vbs.m_pProcessor = m_pPrcs;
            }
            HRESULT hr = (*m_pPrcs)();

            if(FAILED(hr)){
                ActiveScriptError* perr = new ActiveScriptError( m_pPrcs->m_err );
                perr->ulLineNumber = m_pPrcs->m_err->dwHelpContext;
                m_pSite->OnScriptError(perr);
                perr->Release();
            }
        }else
        if(ss == SCRIPTSTATE_UNINITIALIZED){
            // ASP execution is end
            if(m_pPrcs) m_pPrcs->Reset();
            m_stop = false;

            auto i = m_ext.begin();
            while( i != m_ext.end() ){
                i->second = (IDispatch*)nullptr;
                ++i;
            }
        }else{
            // none
        }

        m_ss = ss;
        // m_pSite->OnStateChange(ss);

        return S_OK;
    }
    
    HRESULT STDMETHODCALLTYPE GetScriptState( 
        /* [out] */ __RPC__out SCRIPTSTATE *pssState
    ){
DEBUG("%s\n", __func__)
*pssState = m_ss;
return S_OK;
        return E_NOTIMPL;
    }
    
    HRESULT STDMETHODCALLTYPE Close(void
    ){
DEBUG("%s\n", __func__)
        ReleaseGlobalAndClearModules();//NEEDED: above m_pPrcs
        if(m_pSite){
            m_pSite->Release();
            m_pSite = nullptr;
        }
        if(m_pPrcs){
            m_pPrcs->Release();
            m_pPrcs = nullptr;
        }
        m_ext.clear();
        m_vbs.Clear();
        m_ss = SCRIPTSTATE_CLOSED;
        return S_OK;
    }
    
    HRESULT STDMETHODCALLTYPE AddNamedItem( 
        /* [in] */ __RPC__in LPCOLESTR pstrName,
        /* [in] */ DWORD dwFlags
    ){
DEBUG("%s: %ls 0x%04x\n", __func__, pstrName, dwFlags)
        if(dwFlags & SCRIPTITEM_CODEONLY){
            auto found = m_modules.find(pstrName);
            if(found == m_modules.end()){
                m_modules[pstrName].Attach( new OBModule(m_pSite) );
                return S_OK;
            }else{
                return E_INVALIDARG;
            }
        }

        IUnknown* p = nullptr;
        ITypeInfo* pType = nullptr;
        if( (dwFlags & SCRIPTITEM_ISVISIBLE) && SUCCEEDED(m_pSite->GetItemInfo(pstrName, SCRIPTINFO_IUNKNOWN, &p, &pType)) ){
            IDispatch* pd = nullptr;
            if( SUCCEEDED(p->QueryInterface(IID_IDispatch, (void**)&pd)) ){
                m_ext[pstrName] = (IDispatch*)pd;

                if(dwFlags & SCRIPTITEM_GLOBALMEMBERS){
                    m_vbs.m_addedItems.push_back((IDispatch*)pd);
                }

                pd->Release();
            }
            p->Release();
        }
        return S_OK;
    }
    
    HRESULT STDMETHODCALLTYPE AddTypeLib( 
        /* [in] */ __RPC__in REFGUID rguidTypeLib,
        /* [in] */ DWORD dwMajor,
        /* [in] */ DWORD dwMinor,
        /* [in] */ DWORD dwFlags
    ){
DEBUG("%s\n", __func__)
        return E_NOTIMPL;
    }
    
    HRESULT STDMETHODCALLTYPE GetScriptDispatch( 
        /* [in] */ __RPC__in LPCOLESTR pstrItemName,
        /* [out] */ __RPC__deref_out_opt IDispatch **ppdisp
    ){
DEBUG("%s\n", __func__)
        if(pstrItemName){
            auto found = m_modules.find(pstrItemName);
            if(found != m_modules.end()){
                (*ppdisp = (IDispatch*)found->second)->AddRef();
            }else{
                return E_INVALIDARG;
            }
        }else{
            (*ppdisp = (IDispatch*)this)->AddRef();
        }
        return S_OK;
    }
    
    HRESULT STDMETHODCALLTYPE GetCurrentScriptThreadID( 
        /* [out] */ __RPC__out SCRIPTTHREADID *pstidThread
    ){
DEBUG("%s\n", __func__)
        return E_NOTIMPL;
    }
    
    HRESULT STDMETHODCALLTYPE GetScriptThreadID( 
        /* [in] */ DWORD dwWin32ThreadId,
        /* [out] */ __RPC__out SCRIPTTHREADID *pstidThread
    ){
DEBUG("%s\n", __func__)
        return E_NOTIMPL;
    }
    
    HRESULT STDMETHODCALLTYPE GetScriptThreadState( 
        /* [in] */ SCRIPTTHREADID stidThread,
        /* [out] */ __RPC__out SCRIPTTHREADSTATE *pstsState
    ){
DEBUG("%s\n", __func__)
        return E_NOTIMPL;
    }
    
    HRESULT STDMETHODCALLTYPE InterruptScriptThread( 
        /* [in] */ SCRIPTTHREADID stidThread,
        /* [in] */ __RPC__in const EXCEPINFO *pexcepinfo,
        /* [in] */ DWORD dwFlags
    ){
DEBUG("%s\n", __func__)
        m_stop = true;
        return S_OK;
    }
    
    HRESULT STDMETHODCALLTYPE Clone( 
        /* [out] */ __RPC__deref_out_opt IActiveScript **ppscript
    ){
DEBUG("%s\n", __func__)
        return E_NOTIMPL;
    }

// IObjectSafety
    DWORD m_dwSafety = 0;
    HRESULT STDMETHODCALLTYPE GetInterfaceSafetyOptions(
        REFIID, DWORD *pdwSupportedOptions, DWORD *pdwEnabledOptions
    ){
        *pdwSupportedOptions = INTERFACESAFE_FOR_UNTRUSTED_CALLER | INTERFACESAFE_FOR_UNTRUSTED_DATA;
        *pdwEnabledOptions   = m_dwSafety;
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE SetInterfaceSafetyOptions(
        REFIID, DWORD dwOptionSetMask, DWORD dwEnabledOptions
    ){
        DWORD sup = INTERFACESAFE_FOR_UNTRUSTED_CALLER | INTERFACESAFE_FOR_UNTRUSTED_DATA;
        if(dwOptionSetMask & ~sup) return E_FAIL;
        m_dwSafety = (m_dwSafety & ~dwOptionSetMask) | (dwEnabledOptions & dwOptionSetMask);
        return S_OK;
    }

// IDispatch
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject){
        if(!ppvObject) return E_POINTER;

        if(::IsEqualGUID(riid, IID_ITypeInfo)){
            *ppvObject = (ITypeInfo*)this;
        }else
        if(::IsEqualGUID(riid, IID_ITypeComp)){
            *ppvObject = (ITypeComp*)this;
        }else
        if(::IsEqualGUID(riid, IID_IActiveScriptParse)){
            *ppvObject = (IActiveScriptParse*)this;
        }else
        if(::IsEqualGUID(riid, IID_IActiveScript)){
            *ppvObject = (IActiveScript*)this;
        }else
        if(::IsEqualGUID(riid, IID_IObjectSafety)){
            *ppvObject = (IObjectSafety*)this;
        }else
        if(::IsEqualGUID(riid, IID_IUnknown)){
            *ppvObject = (IDispatch*)this;
        }else
        if(::IsEqualGUID(riid, IID_IDispatch)){
            *ppvObject = (IDispatch*)this;
        }else{
            return E_NOINTERFACE;
        }

        this->AddRef();
        return S_OK;
    }
    ULONG STDMETHODCALLTYPE AddRef(){ return InterlockedIncrement(&m_refc); }
    ULONG STDMETHODCALLTYPE Release(){ LONG refc = InterlockedDecrement(&m_refc); if(!refc){ delete this; return 0; } return refc; }

    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT *pctinfo){
        *pctinfo = 1;
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT iTInfo, LCID lcid, ITypeInfo **ppTInfo){
        if(iTInfo == 0){
            (*ppTInfo = this)->AddRef();
            return S_OK;
        }

        return E_INVALIDARG;
    }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID riid, LPOLESTR *rgszNames, UINT cNames, LCID lcid, DISPID *rgDispId){
        if(m_pPrcs){
            return m_pPrcs->GetIDsOfNames(riid, rgszNames, cNames, lcid, rgDispId);
        }else
        {
            return DISP_E_UNKNOWNNAME;
        }
    }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID dispIdMember, REFIID riid, LCID lcid, WORD wFlags, 
        DISPPARAMS *pDispParams, VARIANT *pVarResult, EXCEPINFO *pExcepInfo, UINT *puArgErr)
    {
        if(m_pPrcs){
            m_pPrcs->m_err.Attach(new Error());

            HRESULT hr = m_pPrcs->Invoke(dispIdMember, riid, lcid, wFlags, pDispParams, pVarResult, pExcepInfo, puArgErr);

            if(FAILED(hr)){
                ActiveScriptError* perr = new ActiveScriptError(
                    L"openvbs",
                    m_pPrcs->m_err->bstrDescription,
                    ToScriptSCode(m_pPrcs->m_err),
                    m_pPrcs->m_err->dwHelpContext,
                    -1,
                    nullptr
                );
                m_pSite->OnScriptError(perr);
                perr->Release();

                hr = SCRIPT_E_REPORTED;
            }

            return hr;
        }else
        {
            return DISP_E_MEMBERNOTFOUND;
        }
    }

// ITypeInfo
    HRESULT STDMETHODCALLTYPE GetTypeAttr(TYPEATTR** ppTypeAttr){
        std::vector<CProcessor::proc_info_t> procs;
        if(m_pPrcs) m_pPrcs->GetProcedures(procs);

        TYPEATTR* ta = new TYPEATTR();
        ta->typekind = TKIND_DISPATCH;
        ta->cFuncs = (WORD)procs.size();
        ta->memidConstructor = MEMBERID_NIL;
        ta->memidDestructor = MEMBERID_NIL;
        *ppTypeAttr = ta;
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetTypeComp(ITypeComp** ppTComp){
        *ppTComp = (ITypeComp*)this;
        this->AddRef();
        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetFuncDesc(UINT index, FUNCDESC** ppFuncDesc){
        std::vector<CProcessor::proc_info_t> procs;
        if(m_pPrcs) m_pPrcs->GetProcedures(procs);

        if(procs.size() <= index) return TYPE_E_ELEMENTNOTFOUND;

        FUNCDESC* fd = new FUNCDESC();{
            fd->memid = procs[index].memid;
            fd->funckind = FUNC_DISPATCH;
            fd->invkind = INVOKE_FUNC;
            fd->callconv = CC_STDCALL;
            fd->cParams = (SHORT)procs[index].numArgs;
            fd->cParamsOpt = 0;
            fd->elemdescFunc.tdesc.vt = procs[index].hasReturn ? VT_VARIANT : VT_VOID;
        }

        *ppFuncDesc = fd;

        return S_OK;
    }
    HRESULT STDMETHODCALLTYPE GetVarDesc(UINT, VARDESC**){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetNames(MEMBERID memid, BSTR* rgBstrNames, UINT cMaxNames, UINT* pcNames){
        *pcNames = 0;
        std::vector<CProcessor::proc_info_t> procs;
        if(m_pPrcs) m_pPrcs->GetProcedures(procs);

        auto i = procs.begin();
        while(i != procs.end()){
            if(i->memid == memid){
                if(1 <= cMaxNames){
                    rgBstrNames[0] = SysAllocString(i->name.c_str());
                    *pcNames = 1;
                }
                return S_OK;
            }
            ++i;
        }
        return TYPE_E_ELEMENTNOTFOUND;
    }
    HRESULT STDMETHODCALLTYPE GetRefTypeOfImplType(UINT, HREFTYPE*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetImplTypeFlags(UINT, INT*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(LPOLESTR*, UINT, MEMBERID*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE Invoke(PVOID, MEMBERID, WORD, DISPPARAMS*, VARIANT*, EXCEPINFO*, UINT*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetDocumentation(MEMBERID, BSTR*, BSTR*, DWORD*, BSTR*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetDllEntry(MEMBERID, INVOKEKIND, BSTR*, BSTR*, WORD*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetRefTypeInfo(HREFTYPE, ITypeInfo**){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE AddressOfMember(MEMBERID, INVOKEKIND, PVOID*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE CreateInstance(IUnknown*, REFIID, PVOID*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetMops(MEMBERID, BSTR*){ return E_NOTIMPL; }
    HRESULT STDMETHODCALLTYPE GetContainingTypeLib(ITypeLib**, UINT*){ return E_NOTIMPL; }
    void STDMETHODCALLTYPE ReleaseTypeAttr(TYPEATTR* pTypeAttr){ delete pTypeAttr; }
    void STDMETHODCALLTYPE ReleaseFuncDesc(FUNCDESC* pFuncDesc){ delete pFuncDesc; }
    void STDMETHODCALLTYPE ReleaseVarDesc(VARDESC*){}

// ITypeComp
    HRESULT STDMETHODCALLTYPE Bind(LPOLESTR szName, ULONG lHashVal, WORD wFlags, ITypeInfo** ppTInfo, DESCKIND* pDescKind, BINDPTR* pBindPtr){
        if(ppTInfo)   *ppTInfo = nullptr;
        if(pDescKind) *pDescKind = DESCKIND_NONE;
        if(pBindPtr)  pBindPtr->lpfuncdesc = nullptr;
        if(wFlags != 0 && !(wFlags & INVOKE_FUNC)) return S_OK;

        std::vector<CProcessor::proc_info_t> procs;
        if(m_pPrcs) m_pPrcs->GetProcedures(procs);

        istring key(szName);
        auto i = procs.begin();
        while(i != procs.end()){
            if(i->name == key){
                if(pBindPtr){
                    FUNCDESC* fd = new FUNCDESC();{
                        fd->memid = i->memid;
                        fd->funckind = FUNC_DISPATCH;
                        fd->invkind = INVOKE_FUNC;
                        fd->callconv = CC_STDCALL;
                        fd->cParams = (SHORT)i->numArgs;
                        fd->cParamsOpt = 0;
                        fd->elemdescFunc.tdesc.vt = i->hasReturn ? VT_VARIANT : VT_VOID;
                    }
                    pBindPtr->lpfuncdesc = fd;
                }
                if(pDescKind) *pDescKind = DESCKIND_FUNCDESC;
                if(ppTInfo){  *ppTInfo = (ITypeInfo*)this; this->AddRef(); }
                return S_OK;
            }
            ++i;
        }
        return S_OK; // same as vbscript.dll with DESCKIND_NONE
    }
    HRESULT STDMETHODCALLTYPE BindType(LPOLESTR, ULONG, ITypeInfo**, ITypeComp**){ return E_NOTIMPL; }
};



class CFactory : public IClassFactory{
private:
    volatile LONG       m_refc   = 1;

public:
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject){
        if(::IsEqualGUID(riid, IID_IClassFactory)){
            *ppvObject = (IClassFactory*)this;
        }else
        if(::IsEqualGUID(riid, IID_IUnknown)){
            *ppvObject = (IClassFactory*)this;
        }else
        {
OLECHAR buf[256];
::StringFromGUID2(riid, buf, 256);
DEBUG("[NOTIMPL]%ls\n", buf)
            return E_NOINTERFACE;
        }

        this->AddRef();
        return S_OK;
    }
    ULONG STDMETHODCALLTYPE AddRef(){ return InterlockedIncrement(&m_refc); }
    ULONG STDMETHODCALLTYPE Release(){ LONG refc = InterlockedDecrement(&m_refc); if(!refc){ delete this; return 0; } return refc; }

    HRESULT STDMETHODCALLTYPE CreateInstance(IUnknown *pUnkOuter, REFIID riid, void **ppvObject){
DEBUG("%s\n", __func__)
        OBScript* p = new OBScript();
        HRESULT hr = p->QueryInterface(riid, ppvObject);
        p->Release();
        return hr;
    }
    
    HRESULT STDMETHODCALLTYPE LockServer(BOOL fLock){
        if(fLock){
            InterlockedIncrement(&m_refc);
        }else{
            InterlockedDecrement(&m_refc);
        }
        return S_OK;
    }
} g_oFactory;









extern "C"{

wchar_t     g_aDLLPath[MAX_PATH]        = L"";

BOOL WINAPI DllMain(HINSTANCE hinstDLL, DWORD fdwReason, LPVOID lpvReserved){
    BOOL bReturn = TRUE;

    switch(fdwReason)
    {
    case DLL_PROCESS_ATTACH:
        {
            ::GetModuleFileNameW(hinstDLL, g_aDLLPath, MAX_PATH);
DEBUG("%s\n", __func__)
        }
        break;
    case DLL_PROCESS_DETACH:
        {
            //none
        }
        break;
    }

    return bReturn;
}

HRESULT CALLBACK DllGetClassObject(REFCLSID rclsid, REFIID riid, LPVOID *ppv){
    g_oFactory.AddRef();
    *ppv = (IClassFactory*)&g_oFactory;

    return S_OK;
}

HRESULT CALLBACK DllCanUnloadNow(){
    //### TODO
    return S_FALSE;
}

STDAPI DllRegisterServer(void)
{
    HRESULT hr = E_FAIL;

    HRESULT RegistCOM(const wchar_t* pProgID, const wchar_t* pCLSID, const wchar_t* pThreadingModel);
    if(
        SUCCEEDED(hr = RegistCOM(L"openvbs", L"{23ADC41D-068C-4D0B-B3F6-0792F675E1B6}", L"Both"))   &&
        true)
    {
        hr = S_OK;
    }

    return hr;
}

STDAPI DllUnregisterServer(void)
{
    HRESULT hr = E_FAIL;

    HRESULT UnregistCOM(const wchar_t* pProgID, const wchar_t* pCLSID);
    if(
        SUCCEEDED(hr = UnregistCOM(L"openvbs", L"{23ADC41D-068C-4D0B-B3F6-0792F675E1B6}"))  &&
        true)
    {
        hr = S_OK;
    }

    return hr;
}



HRESULT RegistCOM(const wchar_t* pProgID, const wchar_t* pCLSID, const wchar_t* pThreadingModel)
{
    HRESULT hr = E_FAIL;



    HKEY hPROGID        = NULL;
    HKEY hPROGID_CLSID  = NULL;
    HKEY hCLSID         = NULL;
    HKEY hCLSID_CLSID   = NULL;
    HKEY hCLSID_CLSID_InProcServer32    = NULL;

    DWORD dwDisposition;

    if(
        ::RegCreateKeyExW(HKEY_CLASSES_ROOT, pProgID, 0, REG_NONE, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE, NULL, &hPROGID, &dwDisposition)  == ERROR_SUCCESS &&
        ::RegCreateKeyExW(hPROGID, L"CLSID", 0, REG_NONE, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE, NULL, &hPROGID_CLSID, &dwDisposition)     == ERROR_SUCCESS &&
        ::RegSetValueExW(hPROGID_CLSID, NULL, 0, REG_SZ, (const BYTE *)pCLSID, 2*38+2)                                                      == ERROR_SUCCESS &&

        ::RegOpenKeyExW(HKEY_CLASSES_ROOT, L"CLSID", 0, KEY_READ | KEY_WRITE, &hCLSID)  == ERROR_SUCCESS &&
            ::RegCreateKeyExW(hCLSID, pCLSID, 0, REG_NONE, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE, NULL, &hCLSID_CLSID, &dwDisposition)                                 == ERROR_SUCCESS &&
            ::RegSetValueExW(hCLSID_CLSID, NULL, 0, REG_SZ, (const BYTE *)pProgID, 2*(DWORD)::wcslen(pProgID)+2)                                                            == ERROR_SUCCESS &&
            ::RegCreateKeyExW(hCLSID_CLSID, L"InProcServer32", 0, REG_NONE, REG_OPTION_NON_VOLATILE, KEY_SET_VALUE, NULL, &hCLSID_CLSID_InProcServer32, &dwDisposition) == ERROR_SUCCESS &&
            ::RegSetValueExW(hCLSID_CLSID_InProcServer32, NULL, 0, REG_SZ, (const BYTE *)g_aDLLPath, 2*(DWORD)::wcslen(g_aDLLPath)+2)                                       == ERROR_SUCCESS &&
            ::RegSetValueExW(hCLSID_CLSID_InProcServer32, L"ThreadingModel", 0, REG_SZ, (const BYTE *)pThreadingModel, 2*(DWORD)::wcslen(pThreadingModel)+2)                == ERROR_SUCCESS &&
        true)
    {
        hr = S_OK;
    }

    if(hPROGID)                     ::RegCloseKey(hPROGID);
    if(hPROGID_CLSID)               ::RegCloseKey(hPROGID_CLSID);
    if(hCLSID)                      ::RegCloseKey(hCLSID);
    if(hCLSID_CLSID)                ::RegCloseKey(hCLSID_CLSID);
    if(hCLSID_CLSID_InProcServer32) ::RegCloseKey(hCLSID_CLSID_InProcServer32);



    return hr;
}

HRESULT UnregistCOM(const wchar_t* pProgID, const wchar_t* pCLSID)
{
    HRESULT hr = E_FAIL;



    HKEY hPROGID        = NULL;
    HKEY hCLSID         = NULL;
    HKEY hCLSID_CLSID   = NULL;

    if(
        ::RegOpenKeyExW(HKEY_CLASSES_ROOT, pProgID, 0, KEY_READ | KEY_WRITE, &hPROGID)  == ERROR_SUCCESS &&
        ::RegDeleteKeyW(hPROGID, L"CLSID")                                              == ERROR_SUCCESS &&
        ::RegDeleteKeyW(HKEY_CLASSES_ROOT, pProgID)                                     == ERROR_SUCCESS &&

        ::RegOpenKeyExW(HKEY_CLASSES_ROOT, L"CLSID", 0, KEY_READ | KEY_WRITE, &hCLSID)  == ERROR_SUCCESS &&
            ::RegOpenKeyExW(hCLSID, pCLSID, 0, KEY_READ | KEY_WRITE, &hCLSID_CLSID)         == ERROR_SUCCESS &&
            ::RegDeleteKeyW(hCLSID_CLSID, L"InProcServer32")                                == ERROR_SUCCESS &&
            ::RegDeleteKeyW(hCLSID, pCLSID)                                                 == ERROR_SUCCESS &&
        true)
    {
        hr = S_OK;
    }

    if(hPROGID)         ::RegCloseKey(hPROGID);
    if(hCLSID)          ::RegCloseKey(hCLSID);
    if(hCLSID_CLSID)    ::RegCloseKey(hCLSID_CLSID);



    return hr;
}

}
