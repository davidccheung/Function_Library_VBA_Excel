import Foundation

// The JSON field names match the web version's saved data ({settings, days}),
// so a backup from either version can be read by the other. Decoding is lenient:
// missing fields fall back to defaults instead of failing the whole file.

public enum RideApp: String, Codable, CaseIterable, Sendable {
    case lyft = "Lyft"
    case uber = "Uber"

    public init(from decoder: Decoder) throws {
        let raw = (try? decoder.singleValueContainer().decode(String.self)) ?? ""
        self = raw.range(of: "uber", options: .caseInsensitive) != nil ? .uber : .lyft
    }
}

public enum RideKind: String, Codable, CaseIterable, Sendable {
    case onDemand = "On-demand"
    case reserved = "Reserved"

    public init(from decoder: Decoder) throws {
        let raw = (try? decoder.singleValueContainer().decode(String.self)) ?? ""
        self = raw == RideKind.reserved.rawValue ? .reserved : .onDemand
    }
}

/// What happened to a planned ride.
public enum RideStatus: String, Codable, CaseIterable, Sendable {
    case done, canceled, skipped, missed

    public var label: String {
        switch self {
        case .done: return "Done"
        case .canceled: return "Rider canceled"
        case .skipped: return "I skipped it"
        case .missed: return "Not logged"
        }
    }
}

public struct DriverSettings: Codable, Equatable, Sendable {
    /// Area you usually start from.
    public var start: String = "dt"
    /// Home area.
    public var end: String = "dt"
    /// On-demand pay you'd expect, $/hr.
    public var base: Double = 22
    /// Car cost per mile, $.
    public var cpm: Double = 0.28
    /// Buffer before each pickup, minutes.
    public var buffer: Double = 15
    /// Loading time per ride, minutes.
    public var load: Double = 4

    public init() {}

    public init(from decoder: Decoder) throws {
        let c = try decoder.container(keyedBy: CodingKeys.self)
        let d = DriverSettings.defaults
        start = (try? c.decodeIfPresent(String.self, forKey: .start)) ?? d.start
        end = (try? c.decodeIfPresent(String.self, forKey: .end)) ?? d.end
        base = (try? c.decodeIfPresent(Double.self, forKey: .base)) ?? d.base
        cpm = (try? c.decodeIfPresent(Double.self, forKey: .cpm)) ?? d.cpm
        buffer = (try? c.decodeIfPresent(Double.self, forKey: .buffer)) ?? d.buffer
        load = (try? c.decodeIfPresent(Double.self, forKey: .load)) ?? d.load
    }

    public static let defaults = DriverSettings()
}

/// One ride, planned or actual. Actual rides also use kind, dtime and tip.
public struct Ride: Codable, Identifiable, Equatable, Sendable {
    public var id: String
    public var app: RideApp = .lyft
    /// Pickup time "HH:MM", or empty.
    public var time: String = ""
    /// Driver's pay, excluding tip.
    public var pay: Double?
    /// Pickup area id.
    public var from: String
    /// Drop-off area id.
    public var to: String
    /// Trip minutes / miles if known; otherwise estimated from the areas.
    public var tmin: Double?
    public var tmi: Double?
    /// Text read from a screenshot (date, addresses).
    public var note: String?
    /// Planned rides: what actually happened, if the driver overrode the automatic match.
    public var status: RideStatus?
    // Actual rides only
    public var kind: RideKind?
    /// Drop-off time "HH:MM", or empty.
    public var dtime: String?
    public var tip: Double?
    /// Id of the planned ride this was copied from.
    public var fromPlan: String?

    public init(id: String = Ride.newId(), app: RideApp = .lyft, time: String = "", pay: Double? = nil,
                from: String, to: String, tmin: Double? = nil, tmi: Double? = nil, note: String? = nil,
                status: RideStatus? = nil, kind: RideKind? = nil, dtime: String? = nil, tip: Double? = nil,
                fromPlan: String? = nil) {
        self.id = id
        self.app = app
        self.time = time
        self.pay = pay
        self.from = from
        self.to = to
        self.tmin = tmin
        self.tmi = tmi
        self.note = note
        self.status = status
        self.kind = kind
        self.dtime = dtime
        self.tip = tip
        self.fromPlan = fromPlan
    }

    public init(from decoder: Decoder) throws {
        let c = try decoder.container(keyedBy: CodingKeys.self)
        id = (try? c.decodeIfPresent(String.self, forKey: .id)) ?? Ride.newId()
        app = (try? c.decodeIfPresent(RideApp.self, forKey: .app)) ?? .lyft
        time = (try? c.decodeIfPresent(String.self, forKey: .time)) ?? ""
        pay = try? c.decodeIfPresent(Double.self, forKey: .pay)
        from = (try? c.decodeIfPresent(String.self, forKey: .from)) ?? "dt"
        to = (try? c.decodeIfPresent(String.self, forKey: .to)) ?? "dt"
        tmin = try? c.decodeIfPresent(Double.self, forKey: .tmin)
        tmi = try? c.decodeIfPresent(Double.self, forKey: .tmi)
        note = try? c.decodeIfPresent(String.self, forKey: .note)
        status = try? c.decodeIfPresent(RideStatus.self, forKey: .status)
        kind = try? c.decodeIfPresent(RideKind.self, forKey: .kind)
        dtime = try? c.decodeIfPresent(String.self, forKey: .dtime)
        tip = try? c.decodeIfPresent(Double.self, forKey: .tip)
        fromPlan = try? c.decodeIfPresent(String.self, forKey: .fromPlan)
    }

    /// Short random id, like the web version's.
    public static func newId() -> String {
        let chars = Array("abcdefghijklmnopqrstuvwxyz0123456789")
        return String((0..<7).map { _ in chars.randomElement()! })
    }

    var isReserved: Bool { kind == .reserved }
}

public struct Plan: Codable, Equatable, Sendable {
    public var rides: [Ride] = []
    public init(rides: [Ride] = []) { self.rides = rides }
    public init(from decoder: Decoder) throws {
        let c = try decoder.container(keyedBy: CodingKeys.self)
        rides = (try? c.decodeIfPresent([Ride].self, forKey: .rides)) ?? []
    }
}

public struct ActualLog: Codable, Equatable, Sendable {
    public var rides: [Ride] = []
    /// Went online / offline, "HH:MM" or empty.
    public var start: String = ""
    public var end: String = ""
    /// Miles driven (from a mileage tracker), if entered.
    public var miles: Double?

    public init() {}
    public init(from decoder: Decoder) throws {
        let c = try decoder.container(keyedBy: CodingKeys.self)
        rides = (try? c.decodeIfPresent([Ride].self, forKey: .rides)) ?? []
        start = (try? c.decodeIfPresent(String.self, forKey: .start)) ?? ""
        end = (try? c.decodeIfPresent(String.self, forKey: .end)) ?? ""
        miles = try? c.decodeIfPresent(Double.self, forKey: .miles)
    }
}

public struct Review: Codable, Equatable, Sendable {
    public var text: String
    /// ISO 8601 time the review was written.
    public var at: String
    public init(text: String, at: String) {
        self.text = text
        self.at = at
    }
}

public struct Day: Codable, Identifiable, Equatable, Sendable {
    /// yyyy-MM-dd
    public var date: String
    public var plan = Plan()
    public var actual = ActualLog()
    public var notes: String = ""
    public var review: Review?

    public var id: String { date }

    public init(date: String) { self.date = date }

    public init(from decoder: Decoder) throws {
        let c = try decoder.container(keyedBy: CodingKeys.self)
        date = (try? c.decodeIfPresent(String.self, forKey: .date)) ?? ""
        plan = (try? c.decodeIfPresent(Plan.self, forKey: .plan)) ?? Plan()
        actual = (try? c.decodeIfPresent(ActualLog.self, forKey: .actual)) ?? ActualLog()
        notes = (try? c.decodeIfPresent(String.self, forKey: .notes)) ?? ""
        review = try? c.decodeIfPresent(Review.self, forKey: .review)
    }
}

/// Everything the app saves: the same shape as the web version's backup.
public struct SavedData: Codable, Equatable, Sendable {
    public var settings = DriverSettings()
    public var days: [String: Day] = [:]

    public init(settings: DriverSettings = DriverSettings(), days: [String: Day] = [:]) {
        self.settings = settings
        self.days = days
    }

    public init(from decoder: Decoder) throws {
        let c = try decoder.container(keyedBy: CodingKeys.self)
        settings = (try? c.decodeIfPresent(DriverSettings.self, forKey: .settings)) ?? DriverSettings()
        let raw = (try? c.decodeIfPresent([String: Day].self, forKey: .days)) ?? [:]
        var fixed: [String: Day] = [:]
        for (key, var day) in raw where DayKey.isValid(key) {
            day.date = key
            fixed[key] = day
        }
        days = fixed
    }

    public static func decode(_ data: Data) throws -> SavedData {
        try JSONDecoder().decode(SavedData.self, from: data)
    }

    public func encoded() throws -> Data {
        let e = JSONEncoder()
        e.outputFormatting = [.prettyPrinted, .sortedKeys]
        return try e.encode(self)
    }
}
