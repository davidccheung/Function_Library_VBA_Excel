import Foundation

/// Rounds half up (toward +infinity), like JavaScript's Math.round, so numbers
/// match the original web version of the app.
public func jsRound(_ x: Double) -> Double { (x + 0.5).rounded(.down) }

/// Matches the web app's /^(\d{1,2}):(\d{2})/ : one or two digits, a colon,
/// two digits, then anything (so "18:30:00" reads as 18:30).
func hourMinute(_ text: String?) -> (hour: Int, minute: Int)? {
    guard let text else { return nil }
    let chars = Array(text)
    func digit(_ i: Int) -> Int? {
        guard i < chars.count, let v = chars[i].asciiValue, (48...57).contains(v) else { return nil }
        return Int(v) - 48
    }
    guard let h1 = digit(0) else { return nil }
    var hour = h1, i = 1
    if let h2 = digit(1) { hour = h1 * 10 + h2; i = 2 }
    guard i < chars.count, chars[i] == ":", let m1 = digit(i + 1), let m2 = digit(i + 2) else { return nil }
    return (hour, m1 * 10 + m2)
}

/// "06:30" or "6:30" -> minutes after midnight. Nil if it isn't a time.
public func minutes(fromTime text: String?) -> Int? {
    guard let hm = hourMinute(text) else { return nil }
    return hm.hour * 60 + hm.minute
}

/// Minutes after midnight -> "6:05 am". Wraps past midnight. Nil -> "—".
public func clockText(_ minutes: Double?) -> String {
    guard let minutes else { return "—" }
    let total = ((Int(jsRound(minutes)) % 1440) + 1440) % 1440
    var h = total / 60
    let m = total % 60
    let ampm = h >= 12 ? "pm" : "am"
    h = h % 12
    if h == 0 { h = 12 }
    return "\(h):\(String(format: "%02d", m)) \(ampm)"
}

/// 12.5 -> "$12.50", 12 -> "$12", -3.456 -> "-$3.46".
public func money(_ value: Double) -> String {
    let rounded = jsRound(abs(value) * 100) / 100
    var text = String(format: "%.2f", rounded)
    if text.hasSuffix(".00") { text.removeLast(3) }
    return (value < 0 ? "-" : "") + "$" + text
}

/// "2026-11-28" -> "Sat, Nov 28".
public func dayLabel(_ date: String, locale: Locale = .current) -> String {
    guard let d = DayKey.date(from: date) else { return date }
    let f = DateFormatter()
    f.locale = locale
    f.setLocalizedDateFormatFromTemplate("EEE MMM d")
    return f.string(from: d)
}

/// Day keys are local calendar dates written as yyyy-MM-dd.
public enum DayKey {
    private static func formatter() -> DateFormatter {
        let f = DateFormatter()
        f.calendar = Calendar(identifier: .gregorian)
        f.locale = Locale(identifier: "en_US_POSIX")
        f.timeZone = .current
        f.dateFormat = "yyyy-MM-dd"
        return f
    }
    public static func string(from date: Date) -> String { formatter().string(from: date) }
    public static func date(from key: String) -> Date? { formatter().date(from: key) }
    public static var today: String { string(from: Date()) }
    public static func isValid(_ key: String) -> Bool {
        key.count == 10 && date(from: key) != nil
    }
}

/// Normalises model output such as "6:05" or "18:30:00" to "HH:MM"; empty if not a time.
func normalisedTime(_ text: String?) -> String {
    guard let hm = hourMinute(text) else { return "" }
    return String(format: "%02d:%02d", min(23, hm.hour), hm.minute)
}
