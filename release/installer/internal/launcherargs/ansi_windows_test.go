package launcherargs

import "testing"

func TestWindowsANSIArgumentRoundTrip(t *testing.T) {
	for _, test := range []struct {
		name     string
		codePage uint32
		value    string
		want     bool
	}{
		{"empty", 1252, "", true},
		{"ASCII with quotes and backslash", 1252, `C:\folder with spaces\file "name"`, true},
		{"representable non-ASCII", 1252, "café €", true},
		{"unrepresentable CJK", 1252, "測試工作簿.json", false},
		{"composition changes ordinal text", 1252, "cafe\u0301", false},
		{"CJK on UTF-8", UTF8CodePage, "測試工作簿.json", true},
		{"supplementary character on UTF-8", UTF8CodePage, "test-🧪.json", true},
		{"representable CJK on 932", 932, "日本語.json", true},
	} {
		t.Run(test.name, func(t *testing.T) {
			got, err := roundTrip(test.codePage, test.value)
			if err != nil || got != test.want {
				t.Fatalf("round trip through Windows code page %d = %v, %v; want %v", test.codePage, got, err, test.want)
			}
		})
	}
}

func TestWindowsANSIRefusalDoesNotEchoArguments(t *testing.T) {
	err := checkCodePage(1252, []string{"-jar", `C:\GridGrind\lib\gridgrind.jar`, "--request", "測試工作簿.json"})
	if err == nil || err.Error() != Refusal(1252) {
		t.Fatalf("expected a Windows ANSI code-page refusal, got %v", err)
	}
}
