import Foundation

/// A pickup / drop-off area in the Salt Lake City region.
public struct Zone: Identifiable, Hashable, Sendable {
    public let id: String
    public let name: String
    public let lat: Double
    public let lng: Double
    /// Canyon / mountain areas get extra drive time.
    public let mountain: Bool

    public init(id: String, name: String, lat: Double, lng: Double, mountain: Bool = false) {
        self.id = id
        self.name = name
        self.lat = lat
        self.lng = lng
        self.mountain = mountain
    }
}

public enum Zones {
    public static let all: [Zone] = [
        Zone(id: "dt", name: "Downtown SLC", lat: 40.7608, lng: -111.8910),
        Zone(id: "air", name: "SLC Airport", lat: 40.7899, lng: -111.9791),
        Zone(id: "uofu", name: "U of U / Foothill", lat: 40.7649, lng: -111.8421),
        Zone(id: "sh", name: "Sugar House", lat: 40.7230, lng: -111.8590),
        Zone(id: "mc", name: "Millcreek / Holladay", lat: 40.6700, lng: -111.8240),
        Zone(id: "ch", name: "Cottonwood Heights", lat: 40.6197, lng: -111.8102),
        Zone(id: "mv", name: "Murray / Midvale", lat: 40.6400, lng: -111.8900),
        Zone(id: "wv", name: "West Valley", lat: 40.6916, lng: -111.9939),
        Zone(id: "wj", name: "West / South Jordan", lat: 40.5900, lng: -111.9600),
        Zone(id: "sa", name: "Sandy", lat: 40.5710, lng: -111.8600),
        Zone(id: "dr", name: "Draper", lat: 40.5247, lng: -111.8638),
        Zone(id: "le", name: "Lehi", lat: 40.3916, lng: -111.8508),
        Zone(id: "po", name: "Orem / Provo", lat: 40.2700, lng: -111.6800),
        Zone(id: "bo", name: "Bountiful", lat: 40.8894, lng: -111.8808),
        Zone(id: "og", name: "Ogden", lat: 41.2230, lng: -111.9738),
        Zone(id: "pc", name: "Park City", lat: 40.6461, lng: -111.4980, mountain: true),
        Zone(id: "sb", name: "Snowbird / Alta", lat: 40.5830, lng: -111.6560, mountain: true),
        Zone(id: "bc", name: "Solitude / Brighton", lat: 40.6200, lng: -111.5900, mountain: true),
    ]

    private static let byId: [String: Zone] = Dictionary(uniqueKeysWithValues: all.map { ($0.id, $0) })

    public static func zone(_ id: String) -> Zone? { byId[id] }
    public static func name(_ id: String) -> String { byId[id]?.name ?? "" }
    public static func isValid(_ id: String?) -> Bool { id.map { byId[$0] != nil } ?? false }
}

/// Rough drive between two areas: road miles and minutes.
public struct TripEstimate: Equatable, Sendable {
    public let miles: Double
    public let minutes: Double
    public init(miles: Double, minutes: Double) {
        self.miles = miles
        self.minutes = minutes
    }
}

/// Straight-line distance in miles.
public func haversineMiles(_ a: Zone, _ b: Zone) -> Double {
    let r = 3958.8
    func rad(_ x: Double) -> Double { x * .pi / 180 }
    let dLat = rad(b.lat - a.lat), dLng = rad(b.lng - a.lng)
    let h = pow(sin(dLat / 2), 2) + cos(rad(a.lat)) * cos(rad(b.lat)) * pow(sin(dLng / 2), 2)
    return 2 * r * asin(h.squareRoot())
}

/// Estimated drive between two areas. Road distance is straight-line x 1.3
/// (x 1.15 more in the canyons); speed depends on how far it is.
public func estimate(from aId: String, to bId: String) -> TripEstimate {
    guard let a = Zones.zone(aId), let b = Zones.zone(bId) else { return TripEstimate(miles: 0, minutes: 0) }
    if aId == bId { return TripEstimate(miles: 3, minutes: 9) }
    let d = haversineMiles(a, b)
    let mountain = a.mountain || b.mountain
    let road = d * 1.3 * (mountain ? 1.15 : 1)
    let speed: Double = d < 5 ? 25 : d < 15 ? 40 : 55
    return TripEstimate(
        miles: jsRound(road * 10) / 10,
        minutes: jsRound(road / speed * 60 + 4 + (mountain ? 12 : 0))
    )
}
