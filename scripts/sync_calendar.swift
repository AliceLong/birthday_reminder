import Foundation
import EventKit

struct Friend: Decodable {
    let id: String
    let name: String
    let birth_year: Int?
    let birth_month: Int
    let birth_day: Int
    let favorites: String
    let gift_ideas: String
    let notes: String
    let reminder_enabled: Bool
}

enum SyncFailure: Error, LocalizedError {
    case invalidArguments
    case denied
    case noSource

    var errorDescription: String? {
        switch self {
        case .invalidArguments:
            return "缺少输入文件路径。"
        case .denied:
            return "没有获得日历访问权限。"
        case .noSource:
            return "没有找到可写入的日历来源。"
        }
    }
}

func requestAccess(store: EKEventStore) -> Bool {
    let semaphore = DispatchSemaphore(value: 0)
    var granted = false

    if #available(macOS 14.0, *) {
        store.requestFullAccessToEvents { accessGranted, _ in
            granted = accessGranted
            semaphore.signal()
        }
    } else {
        store.requestAccess(to: .event) { accessGranted, _ in
            granted = accessGranted
            semaphore.signal()
        }
    }

    _ = semaphore.wait(timeout: .now() + 90)
    return granted
}

func preferredSource(store: EKEventStore) -> EKSource? {
    if let local = store.sources.first(where: { $0.sourceType == .local }) {
        return local
    }
    if let defaultSource = store.defaultCalendarForNewEvents?.source {
        return defaultSource
    }
    if let calDav = store.sources.first(where: { $0.sourceType == .calDAV || $0.sourceType == .exchange }) {
        return calDav
    }
    return store.sources.first
}

func nextBirthdayDate(month: Int, day: Int) -> Date? {
    let calendar = Calendar(identifier: .gregorian)
    let now = Date()
    let currentYear = calendar.component(.year, from: now)

    for year in currentYear...(currentYear + 8) {
        var components = DateComponents()
        components.year = year
        components.month = month
        components.day = day
        components.hour = 9
        components.minute = 0
        components.timeZone = .current
        if let candidate = calendar.date(from: components), candidate >= now.addingTimeInterval(-86400) {
            return candidate
        }
    }
    return nil
}

func eventNotes(for friend: Friend) -> String {
    var parts: [String] = []
    if !friend.favorites.isEmpty {
        parts.append("喜欢的东西：\(friend.favorites)")
    }
    if !friend.gift_ideas.isEmpty {
        parts.append("礼物想法：\(friend.gift_ideas)")
    }
    if !friend.notes.isEmpty {
        parts.append("备注：\(friend.notes)")
    }
    parts.append("ManagedBy=好友生日提醒")
    return parts.joined(separator: "\n")
}

do {
    guard CommandLine.arguments.count >= 2 else {
        throw SyncFailure.invalidArguments
    }

    let jsonPath = CommandLine.arguments[1]
    let calendarName = CommandLine.arguments.count >= 3 ? CommandLine.arguments[2] : "好友生日提醒（自动生成）"

    let inputURL = URL(fileURLWithPath: jsonPath)
    let inputData = try Data(contentsOf: inputURL)
    let friends = try JSONDecoder().decode([Friend].self, from: inputData)

    let store = EKEventStore()
    guard requestAccess(store: store) else {
        throw SyncFailure.denied
    }

    let oldCalendars = store.calendars(for: .event).filter { $0.title == calendarName }
    for calendar in oldCalendars {
        try store.removeCalendar(calendar, commit: false)
    }
    if !oldCalendars.isEmpty {
        try store.commit()
    }

    guard let source = preferredSource(store: store) else {
        throw SyncFailure.noSource
    }

    let calendar = EKCalendar(for: .event, eventStore: store)
    calendar.title = calendarName
    calendar.source = source
    try store.saveCalendar(calendar, commit: true)

    var syncedCount = 0
    for friend in friends where friend.reminder_enabled {
        guard let startDate = nextBirthdayDate(month: friend.birth_month, day: friend.birth_day) else {
            continue
        }
        let event = EKEvent(eventStore: store)
        event.calendar = calendar
        event.title = "\(friend.name) 生日"
        event.notes = eventNotes(for: friend)
        event.timeZone = .current
        event.startDate = startDate
        event.endDate = startDate.addingTimeInterval(3600)
        event.addRecurrenceRule(EKRecurrenceRule(recurrenceWith: .yearly, interval: 1, end: nil))
        event.addAlarm(EKAlarm(relativeOffset: -Double(5 * 24 * 60 * 60)))
        try store.save(event, span: .thisEvent, commit: false)
        syncedCount += 1
    }

    try store.commit()
    print("已同步 \(syncedCount) 个生日提醒到“\(calendarName)”")
} catch {
    FileHandle.standardError.write(Data("同步失败：\(error.localizedDescription)\n".utf8))
    exit(1)
}
