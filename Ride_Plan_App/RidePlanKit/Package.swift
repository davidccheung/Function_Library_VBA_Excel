// swift-tools-version:5.9
import PackageDescription

let package = Package(
    name: "RidePlanKit",
    platforms: [.iOS(.v17), .macOS(.v14)],
    products: [
        .library(name: "RidePlanKit", targets: ["RidePlanKit"]),
    ],
    targets: [
        .target(name: "RidePlanKit"),
        .testTarget(name: "RidePlanKitTests", dependencies: ["RidePlanKit"]),
    ]
)
