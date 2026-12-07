// Appended to the verified scratch copy of graphics_storage.zig by the native VT qualification job.
test "RedSalamander placement allocator observations" {
    const testing = std.testing;
    const io = testing.io;
    var terminal_state = try terminal.Terminal.init(io, testing.allocator, .{
        .cols = 4,
        .rows = 4,
    });
    defer terminal_state.deinit(testing.allocator);

    var observed = testing.FailingAllocator.init(testing.allocator, .{});
    const allocator = observed.allocator();
    {
        var storage: ImageStorage = .{};
        defer storage.deinit(allocator, terminal_state.screens.active);
        try storage.addImage(io, allocator, terminal_state.screens.active, .{
            .id = 1,
            .width = 1,
            .height = 1,
        });
        const image_bytes = observed.allocated_bytes - observed.freed_bytes;
        try testing.expectEqual(@as(usize, 0), storage.placementAllocatedBytes());

        var growths: usize = 0;
        var previous_capacity = storage.placements.capacity();
        for (0..128) |_| {
            const placement: ImageStorage.Placement = .{ .location = .{
                .pin = try trackPin(&terminal_state, .{ .x = 0, .y = 0 }),
            } };
            storage.addPlacement(io, allocator, terminal_state.screens.active, 1, 0, placement) catch |err| {
                placement.deinit(terminal_state.screens.active);
                return err;
            };
            const live_bytes = observed.allocated_bytes - observed.freed_bytes;
            try testing.expectEqual(live_bytes - image_bytes, storage.placementAllocatedBytes());
            if (previous_capacity != storage.placements.capacity()) {
                previous_capacity = storage.placements.capacity();
                growths += 1;
            }
        }
        try testing.expect(growths >= 3);
        const retained_bytes = observed.allocated_bytes - observed.freed_bytes;
        storage.setPlacementLimits(128, ImageStorage.maximum_placement_bytes);
        {
            const rejected: ImageStorage.Placement = .{ .location = .{
                .pin = try trackPin(&terminal_state, .{ .x = 0, .y = 0 }),
            } };
            const result = storage.addPlacement(io, allocator, terminal_state.screens.active, 1, 0, rejected);
            if (result) {
                return error.UnexpectedSuccessfulPlacement;
            } else |err| {
                rejected.deinit(terminal_state.screens.active);
                try testing.expect(err == error.OutOfMemory);
            }
        }
        try testing.expectEqual(retained_bytes, observed.allocated_bytes - observed.freed_bytes);
        try testing.expectEqual(@as(usize, 128), storage.placementCount());

        storage.removePlacementsByImageId(terminal_state.screens.active, 1);
        try testing.expectEqual(@as(usize, 0), storage.placementCount());
        try testing.expectEqual(retained_bytes, observed.allocated_bytes - observed.freed_bytes);
        try testing.expectEqual(retained_bytes - image_bytes, storage.placementAllocatedBytes());
        std.debug.print("RedSalamander observed {} growths and {} retained placement bytes\n", .{
            growths,
            retained_bytes - image_bytes,
        });
    }
    try testing.expectEqual(observed.allocated_bytes, observed.freed_bytes);
}
