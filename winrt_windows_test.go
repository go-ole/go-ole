//go:build windows
// +build windows

package ole

import "testing"

func TestHStringRoundTrip(t *testing.T) {
	// Characters outside the Basic Multilingual Plane take two UTF-16 code units each.
	for _, s := range []string{"", "abc", "\U0001F600", "a\U0001F600b", "\U00020000\U0001F600"} {
		h, err := NewHString(s)
		if err != nil {
			t.Fatalf("NewHString(%q): %v", s, err)
		}
		got := h.String()
		if err := DeleteHString(h); err != nil {
			t.Errorf("DeleteHString(%q): %v", s, err)
		}
		if got != s {
			t.Errorf("NewHString(%q).String() = %q", s, got)
		}
	}
}
