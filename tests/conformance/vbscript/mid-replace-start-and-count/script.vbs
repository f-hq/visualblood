Option Explicit
WScript.Echo Replace("abcabcabc", "a", "X", 2, 1) & "|" & Replace("AbCaBc", "ab", "Z", 1, -1, 1) & "|" & Replace("abc", "a", "X", 10)
WScript.Echo "[" & Mid("abcdef", 10, 2) & "]|" & InStr(1, "abc", "") & "|" & InStr(5, "abc", "") & "|" & InStr(1, "AbC", "b", 1)
