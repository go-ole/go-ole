//go:build windows
// +build windows

package ole

import (
	"fmt"
	"syscall"
	"testing"
	"time"
	"unsafe"
)

// fakeInvoke is an IDispatch::Invoke behaving like a spec-abiding Automation
// server. Through every BYREF argument it writes a value that encodes the
// argument's rgvarg position, so a mix-up between rgvarg order (reversed) and
// parameter order shows up as a wrong value rather than a plausible one:
//
//	VT_BOOL|VT_BYREF  <- 0x0001 (what e.g. zkemkeeper writes; not VARIANT_TRUE)
//	VT_I4|VT_BYREF    <- 100 + rgvarg index
//	VT_BSTR|VT_BYREF  <- fresh BSTR "arg<rgvarg index>" or a replacement date
//
// It lets the out-parameter marshaling in invoke be tested without a
// registered COM server.
func fakeInvoke(this, dispIdMember, riid, lcid, wFlags, pDispParams, pVarResult, pExcepInfo, puArgErr uintptr) uintptr {
	dp := (*DISPPARAMS)(unsafe.Pointer(pDispParams))
	args := (*[1 << 10]VARIANT)(unsafe.Pointer(dp.rgvarg))[:dp.cArgs:dp.cArgs]
	for i := range args {
		p := unsafe.Pointer(uintptr(args[i].Val))
		switch args[i].VT {
		case VT_BOOL | VT_BYREF:
			*(*int16)(p) = 1
		case VT_I4 | VT_BYREF:
			*(*int32)(p) = int32(100 + i)
		case VT_BSTR | VT_BYREF:
			cell := (**uint16)(p)
			if *cell == nil {
				*cell = (*uint16)(unsafe.Pointer(SysAllocString(fmt.Sprintf("arg%d", i))))
				continue
			}
			// Check the first UTF-16 unit before reading a BSTR length prefix.
			// A Go string header would point to packed UTF-8 bytes instead.
			if i != 1 || **cell != '2' || BstrToString(*cell) != "2024-02-29 23:45:06" {
				return E_INVALIDARG
			}
			if dispIdMember == 2 { // Leave the input untouched.
				continue
			}
			SysFreeString((*int16)(unsafe.Pointer(*cell)))
			replacement := "2024-03-01 01:02:03"
			if dispIdMember == 3 {
				replacement = "not a date"
			}
			*cell = (*uint16)(unsafe.Pointer(SysAllocString(replacement)))
		}
	}
	return S_OK
}

func newFakeDispatch() *IDispatch {
	vt := &IDispatchVtbl{Invoke: syscall.NewCallback(fakeInvoke)}
	obj := &struct{ vtbl *IDispatchVtbl }{vt}
	return (*IDispatch)(unsafe.Pointer(obj))
}

func TestInvokeByRefTime(t *testing.T) {
	loc := time.FixedZone("UTC+05:30", 5*3600+30*60)
	input := time.Date(2024, time.February, 29, 23, 45, 6, 123456789, loc)
	disp := newFakeDispatch()
	for _, tc := range []struct {
		id   int32
		want time.Time
	}{
		{1, time.Date(2024, time.March, 1, 1, 2, 3, 0, loc)},
		{2, input}, // An unchanged BSTR must not truncate subsecond precision.
		{3, input}, // An invalid date must not overwrite the original.
	} {
		date := input
		var label string
		if _, err := disp.Invoke(tc.id, DISPATCH_METHOD, &date, &label); err != nil {
			t.Fatalf("Invoke(%d) failed: %v", tc.id, err)
		}
		if date != tc.want || label != "arg0" {
			t.Errorf("Invoke(%d) got (%v, %q), want (%v, %q)", tc.id, date, label, tc.want, "arg0")
		}
	}
}

// The shape of zkemkeeper's SSR_GetUserInfo(machine, id, &name, &password,
// &privilege, &enabled): six parameters, out-parameters at positions 2..5.
// rgvarg index = 5 - parameter index.
func TestInvokeByRefOutParamsKeepTheirPosition(t *testing.T) {
	disp := newFakeDispatch()
	var name, password string
	var privilege int32
	if _, err := invoke(disp, 1, DISPATCH_METHOD, int32(1), int32(4711), &name, &password, &privilege, int32(0)); err != nil {
		t.Fatal(err)
	}
	if name != "arg3" {
		t.Errorf("name (params[2]) = %q, want %q", name, "arg3")
	}
	if password != "arg2" {
		t.Errorf("password (params[3]) = %q, want %q", password, "arg2")
	}
	if privilege != 101 {
		t.Errorf("privilege (params[4]) = %d, want 101", privilege)
	}
}
