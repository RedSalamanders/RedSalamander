#include "CompareDirectoriesEngine.Tests.Runner.h"

#ifdef ENABLE_TESTS

#include "Framework.h"

#include "ConnectionProfileUtils.h"
#include "FindFilesWindow.h"
#include "FolderViewIncrementalSearch.h"
#include "LocalSearchIndexCore.h"
#include "SearchFallbackEngine.h"
#include "SearchServiceBroker.h"
#include "SearchTextHelpers.h"
#include "SelfTest/FileOperations/FolderWindow.FileOperations.Tests.Runner.h"
#include "SqliteIndexStore.h"
#include "TestSupport/TestSupport.Tests.ChildProcess.h"
#include "TestSupport/TestSupport.Tests.Runner.h"
#include "YyjsonHelpers.h"

#include <DxUi/DxUi.h>
#include <algorithm>
#include <array>
#include <atomic>
#include <chrono>
#include <clocale>
#include <condition_variable>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <filesystem>
#include <format>
#include <fstream>
#include <iterator>
#include <limits>
#include <mutex>
#include <new>
#include <optional>
#include <span>
#include <string>
#include <string_view>
#include <thread>
#include <vector>

#include <AccCtrl.h>
#include <AclAPI.h>
#include <winioctl.h>

#pragma warning(push)
// WIL: C4625 (copy ctor deleted), C4626 (copy assign deleted), C5026 (move ctor deleted), C5027 (move assign deleted)
#pragma warning(disable : 4625 4626 5026 5027 28182)
#include <sqlite3.h>
#include <wil/com.h>
#include <wil/resource.h>
#pragma warning(pop)

#include "Common.Tests.Runner.h"
#include "Common.Tests.SandboxPath.h"
#include "CompareDirectoriesEngine.h"
#include "ConnectionSecrets.h"
#include "CrashHandler.h"
#include "CrashQuarantine.h"
#include "FileSystemPluginManager.h"
#include "Helpers.h"
#include "HostServices.h"
#include "PlugInterfaces/DriveInfo.h"
#include "PlugInterfaces/Factory.h"
#include "PlugInterfaces/Host.h"
#include "PlugInterfaces/Informations.h"
#include "PlugInterfaces/NavigationMenu.h"
#include "RedSalamander.h"
#include "SessionState.h"
#include "SettingsStore.h"
#include "WindowsHello.h"

static Common::Settings::Settings& g_settings = GetApplicationSettingsForSelfTest();

namespace
{
constexpr std::wstring_view kBuiltinLocalFileSystemId            = L"builtin/file-system";
constexpr std::wstring_view kBuiltinDummyFileSystemId            = L"builtin/file-system-dummy";
constexpr std::wstring_view kBuiltin7zFileSystemId               = L"builtin/file-system-7z";
constexpr std::wstring_view kBuiltinFtpFileSystemId              = L"builtin/file-system-ftp";
constexpr std::wstring_view kBuiltinSftpFileSystemId             = L"builtin/file-system-sftp";
constexpr std::wstring_view kBuiltinScpFileSystemId              = L"builtin/file-system-scp";
constexpr std::wstring_view kBuiltinImapFileSystemId             = L"builtin/file-system-imap";
constexpr std::wstring_view kBuiltinGoogleDriveFileSystemId      = L"builtin/file-system-gdrive";
constexpr std::wstring_view kBuiltinS3FileSystemId               = L"builtin/file-system-s3";
constexpr std::wstring_view kBuiltinMtpFileSystemId              = L"builtin/file-system-mtp";
constexpr std::wstring_view kBuiltinOneDrivePersonalFileSystemId = L"builtin/file-system-onedrive-personal";
constexpr std::wstring_view kBuiltinOneDriveBusinessFileSystemId = L"builtin/file-system-onedrive-business";
constexpr std::wstring_view kBuiltinSharePointFileSystemId       = L"builtin/file-system-sharepoint";

constexpr std::wstring_view kSelfTestEnvConnFtp              = L"REDSALAMANDER_SELFTEST_CONN_FTP";
constexpr std::wstring_view kSelfTestEnvConnSftp             = L"REDSALAMANDER_SELFTEST_CONN_SFTP";
constexpr std::wstring_view kSelfTestEnvConnScp              = L"REDSALAMANDER_SELFTEST_CONN_SCP";
constexpr std::wstring_view kSelfTestEnvConnImap             = L"REDSALAMANDER_SELFTEST_CONN_IMAP";
constexpr std::wstring_view kSelfTestEnvConnS3               = L"REDSALAMANDER_SELFTEST_CONN_S3";
constexpr std::wstring_view kSelfTestEnvConnOneDrivePersonal = L"REDSALAMANDER_SELFTEST_CONN_ONEDRIVE_PERSONAL";
constexpr std::wstring_view kSelfTestEnvConnOneDriveBusiness = L"REDSALAMANDER_SELFTEST_CONN_ONEDRIVE_BUSINESS";
constexpr std::wstring_view kSelfTestEnvConnSharePoint       = L"REDSALAMANDER_SELFTEST_CONN_SHAREPOINT";
constexpr std::wstring_view kSelfTestEnvSmbRoot              = L"REDSALAMANDER_SELFTEST_SMB_ROOT";

constexpr std::wstring_view kSelfTestDefaultConnFtp              = L"FileOpsSelfTest FTP";
constexpr std::wstring_view kSelfTestDefaultConnSftp             = L"FileOpsSelfTest SFTP";
constexpr std::wstring_view kSelfTestDefaultConnScp              = L"FileOpsSelfTest SCP";
constexpr std::wstring_view kSelfTestDefaultConnImap             = L"FileOpsSelfTest IMAP";
constexpr std::wstring_view kSelfTestDefaultConnS3               = L"FileOpsSelfTest S3";
constexpr std::wstring_view kSelfTestDefaultConnOneDrivePersonal = L"FileOpsSelfTest OneDrive Personal";
constexpr std::wstring_view kSelfTestDefaultConnOneDriveBusiness = L"FileOpsSelfTest OneDrive Business";
constexpr std::wstring_view kSelfTestDefaultConnSharePoint       = L"FileOpsSelfTest SharePoint";
constexpr uint32_t kWarmIndexedFirstBatchTargetMs                = 100u;
constexpr uint32_t kWarmIndexedFirstBatchBudgetMs                = 250u;

constexpr std::wstring_view kCompareCaseNames[] = {
    L"local_search_qi_and_capabilities",
    L"local_search_callback_contract",
    L"local_search_backend_preferences_roundtrip",
    L"local_search_scan_wide_tree_parallel_walk_name_only",
    L"local_search_scan_deferred_path_materialization",
    L"local_search_name_wildcard_recursive",
    L"local_search_name_windows_filesystem_case_parity",
    L"local_search_content_literal",
    L"local_search_name_and_content_and_semantics",
    L"local_search_invalid_query_rejected",
    L"local_index_core_progress_counters_are_batched",
    L"local_index_core_ntfs_seed_scratch_owns_storage",
    L"local_index_core_usn_seed_arena_preserves_unicode_records",
    L"local_index_core_snapshot_reload",
    L"local_index_fileops_artifacts_remain_visible",
    L"local_index_core_query_honors_cancel_check",
    L"local_index_core_refs_probe_and_query_if_available",
    L"local_index_core_journal_unavailable_rebuild_is_root_scoped",
    L"local_index_core_native_enumeration_rejection_preserves_root_results",
    L"local_index_core_journal_replay_rename_delete_create",
    L"local_index_core_journal_replay_directory_moves_snapshot",
    L"local_index_core_journal_replay_invalidated_rebuilds",
    L"local_index_core_snapshot_corruption_rebuild",
    L"local_index_core_usn_record_bounds_reject_corruption",
    L"search_service_broker_query_batch_rejects_oversized_count",
    L"search_service_broker_buffered_query_caps_unbounded_stream",
    L"search_source_allocation_and_folding_guard",
    L"search_low_hardening_smoke",
    L"search_service_broker_stalled_query_honors_cancel",
    L"search_service_broker_streaming_query_honors_cancel",
    L"sqlite_index_store_bootstrap_creates_schema",
    L"sqlite_index_store_manual_compaction_reclaims_space",
    L"sqlite_index_store_automatic_checkpoint_truncates_wal",
    L"sqlite_index_store_automatic_compaction_is_bounded",
    L"sqlite_index_store_automatic_rewrites_legacy_auto_vacuum",
    L"search_service_rejects_device_root_and_continues",
    L"search_service_slow_partial_client_does_not_block_next_client",
    L"search_service_sqlite_legacy_auto_vacuum_queues_idle_maintenance",
    L"sqlite_index_store_upgrade_paths",
    L"sqlite_index_store_load_and_apply_journal_delta",
    L"sqlite_index_store_root_lookup_case_insensitive",
    L"local_index_core_sqlite_option_keeps_snapshot_runtime_store",
    L"local_index_core_sqlite_cold_start_bypasses_snapshot_runtime_store",
    L"local_index_core_sqlite_authoritative_replays_without_snapshot_runtime_store",
    L"local_index_core_sqlite_authoritative_replays_directory_moves",
    L"local_index_core_sqlite_authoritative_reseeds_after_store_loss_during_replay",
    L"local_index_core_sqlite_cold_start_stale_root_refreshes_before_query",
    L"local_index_core_sqlite_direct_query_freshness_policy",
    L"local_index_core_sqlite_unrelated_pending_legacy_keeps_requested_ready",
    L"local_index_core_sqlite_sidecar_imports_legacy_snapshot",
    L"local_index_core_sqlite_prefilter_classifies_name_patterns",
    L"sqlite_index_store_read_queries_stay_readonly_under_writer_lock",
    L"sqlite_index_store_prefix_prefilter_uses_range_and_literal_metacharacters",
    L"local_search_native_matches_host_fallback",
    L"local_search_native_unicode_long_path_matches_host_fallback",
    L"local_search_scan_follow_symlink_loop_guard",
    L"local_search_fallback_follow_symlink_loop_guard",
    L"local_search_fallback_single_pass_large_directory",
    L"local_search_fallback_malformed_entry_skips_with_warning",
    L"test_support_child_process_runner_contract",
    L"search_service_help_lists_cli_options",
    L"search_service_compact_cli_runs_manual_sqlite_maintenance",
    L"search_service_compact_request_roundtrip",
    L"search_service_sqlite_status_reports_maintenance_history",
    L"search_service_sqlite_idle_maintenance_queue_and_completion",
    L"search_service_sqlite_delete_burst_maintenance_preserves_query_parity",
    L"search_service_sqlite_bootstrap_status_roundtrip",
    L"search_service_sqlite_cold_start_bypasses_snapshot_runtime_store",
    L"search_service_sqlite_ntfs_traversal_seed_stays_degraded",
    L"search_service_sqlite_cold_start_stale_root_refreshes_before_query",
    L"search_service_sqlite_external_rotation_refreshes_without_retry",
    L"search_service_sqlite_invalid_store_falls_back_live_scan",
    L"search_service_sqlite_query_failure_falls_back_live_scan",
    L"search_service_sqlite_midquery_failure_restarts_live_scan_without_duplicates",
    L"search_service_sqlite_prefilter_roundtrip",
    L"search_service_sqlite_status_reports_pending_legacy_import",
    L"search_service_sqlite_startup_warmup_failure_status_roundtrip",
    L"search_service_binary_uses_console_subsystem",
    L"search_service_default_identity_matches_build",
    L"local_search_index_status_snapshot_does_not_wait_for_warmup",
    L"local_search_index_nowait_query_does_not_wait_for_warmup",
    L"local_search_index_opportunistic_query_does_not_wait_for_warmup",
    L"search_service_sqlite_default_store_uses_build_specific_programdata_root",
    L"search_service_sqlite_seeded_default_store_reuses_build_specific_programdata_root",
    L"search_service_discovers_fixed_local_roots_on_start",
    L"search_service_sqlite_startup_warms_overridden_roots",
    L"search_service_foreground_rejects_second_instance",
    L"search_service_store_writer_ownership_is_resource_scoped",
    L"search_service_foreground_logs_request_status",
    L"search_service_status_and_query_roundtrip",
    L"search_service_query_reports_live_progress",
    L"search_service_filters_cached_descendants_denied_to_client",
    L"search_service_transient_authorization_failure_is_incomplete_not_cached",
    L"search_service_candidate_impersonation_failure_is_incomplete_warning",
    L"local_search_service_indexed_name_latency_and_parity",
    L"local_search_service_matches_host_fallback",
    L"local_search_service_single_request_uses_query",
    L"local_search_service_content_early_stop_stats",
    L"local_search_service_protocol_mismatch_falls_back_local_index",
    L"local_search_service_disconnect_falls_back_local_index",
    L"search_service_fixture_connect_retries_missing_instance",
    L"search_service_multi_client_and_rebuild_control",
    L"search_service_rebuild_deleted_root_purges_index",
    L"search_text_helpers_decoding_and_binary",
    L"search_invariant_case_folding_consistency",
    L"search_text_helpers_chunk_overlap_literal_and_regex",
    L"host_fallback_regex_rejected_single_completion",
    L"host_fallback_regex_oversized_content_reports_overflow",
    L"local_index_core_regex_complexity_limit_warns",
    L"local_search_regex_complexity_limit_warns",
    L"host_fallback_regex_cancel_before_after_name_candidate",
    L"host_fallback_search_local_plugin_path_root",
    L"host_fallback_search_content_degraded_without_io",
    L"host_fallback_search_access_denied_warning",
    L"host_fallback_search_short_read_and_cancel",
    L"host_fallback_search_dummy_name_only",
    L"host_fallback_search_7z_name_only",
    L"host_fallback_search_remote_ftp_name_only",
    L"search_service_missing_pipe_retry_is_cancellable",
    L"local_search_service_root_rejection_does_not_arm_transport_cooldown",
    L"search_service_transient_parent_failure_is_cached_and_warns_batch_and_completion",
    L"local_search_sqlite_generation_probe_skips_steady_state_and_detects_bump",
    L"local_search_junction_alias_hydration_indexes_alias_only_descendant_once",
    L"sqlite_maintenance_busy_checkpoint_and_callback_skip_observability",
    L"host_services_startup_selection",
    L"host_services_startup_context",
    L"windows_hello_cache",
    L"oauth_refresh_token_storage",
    L"oauth_authmode_roundtrip",
    L"google_drive_plugin_contract",
    L"google_drive_navigation_menu_callback_clear_drains",
    L"google_drive_cleared_client_id_requires_configuration",
    L"google_drive_connection_requires_refresh_token",
    L"onedrive_personal_cleared_client_id_requires_configuration",
    L"unique",
    L"typemismatch",
    L"size",
    L"time",
    L"attributes",
    L"content",
    L"content_dual_io",
    L"content_equal_size_equal_mtime_differs",
    L"content_unknown_size_streaming_compare",
    L"content_no_io_disables_compareContent",
    L"content_size_mismatch_no_pending",
    L"zero_vs_nonzero_content",
    L"unicode_filenames",
    L"content short reads",
    L"subdir pending",
    L"subdirs",
    L"select_subdirs_only_in_one_pane",
    L"sync_manifest_nested_differences_only",
    L"sync_manifest_move_preserves_identical_children",
    L"sync_manifest_not_ready_without_cached_decision",
    L"sync_manifest_pending_blocks_and_schedules",
    L"no_sync_deep_scan",
    L"subdirattrs",
    L"missing folder",
    L"missing_side_empty_enumeration",
    L"failed_enumeration_retries_without_version_bump",
    L"reparse",
    L"dummy_content",
    L"normalized_name_collision_preserves_same_side_entries",
    L"deep_tree",
    L"invalidate",
    L"concurrent_get_or_compute_decision",
    L"empty_directories",
    L"ignore",
    L"ignore_direct_navigation_subtree",
    L"ignore_multiple_patterns",
    L"ignore_pattern_length_cap",
    L"ignore_pattern_count_cap",
    L"ignore_wildcard_pathology_runtime_bound",
    L"crash_quarantine_synthetic_marker",
    L"showIdentical",
    L"content_pending_elided",
    L"setCompareEnabled",
    L"invalidateForPath",
    L"decisionUpdatedCallback",
    L"uiVersion",
    L"accessors",
    L"plugin_path_math",
    L"connection_display_url",
    L"try_make_relative_outside_root",
    L"baseInterfaces",
    L"contentCacheHit",
    L"content_cache_hit_skips_io",
    L"root_decision_empty_directories",
    L"zeroByteContent",
    L"setSettingsInvalidates",
    L"setRoots_resets_and_bumps_version",
    L"dircache_not_polluted_by_compare_scan",
    L"content_queue_bounded_hi_lo",
    L"decision_cache_eviction_budget_pins_visible",
    L"decision_cache_eviction_budget_pending_wide_tree",
    L"decision_cache_evicted_content_update_reaches_ancestor",
    L"cancel_completes_bounded",
    L"invalid_directory_entry_buffer",
    L"invalidate_drops_stale_inflight_scan_writeback",
    L"scan_inflight_stamp_guards_restart",
    L"content_inflight_stamp_guards_restart",
    L"worker_shutdown_joins_before_state_teardown",
    L"directory_size_local_callback_contract",
    L"directory_size_dummy_callback_contract",
    L"directory_size_7z_callback_contract",
    L"remote_file_s3",
    L"remote_s3_directory_size_callback_contract",
    L"remote_s3_pagination",
    L"remote_file_onedrive_personal",
    L"remote_onedrive_personal_directory_size_callback_contract",
    L"remote_file_onedrive_business",
    L"remote_onedrive_business_directory_size_callback_contract",
    L"remote_file_sharepoint",
    L"remote_sharepoint_directory_size_callback_contract",
    L"remote_file_ftp",
    L"remote_file_sftp",
    L"remote_file_scp",
    L"remote_file_imap",
    L"remote_file_smb",
    L"remote_ftp_directory_size_callback_contract",
    L"remote_ftp_native_rename",
    L"remote_scp_native_rename",
    L"remote_ftp_continue_on_error_partial",
    L"mtp_factory_single_mode_id_contract",
    L"mtp_live_device_smoke",
    L"mtp_queryinterface_matrix",
    L"mtp_json_return_buffers_are_bounded",
    L"mtp_capabilities_are_instance_honest",
    L"mtp_path_scheme_and_device_key_normalization",
    L"mtp_duplicate_names_require_stable_suffix",
    L"mtp_disconnect_mid_enumeration_surfaces_error",
    L"mtp_unload_quiet_point_no_callback_after_clear",
    L"mtp_drive_info_and_disconnect_menu",
    L"mtp_hung_device_times_out",
    L"mtp_watchdog_requests_backend_cancel",
    L"mtp_runtime_refresh_defers_when_worker_quarantined",
    L"mtp_mutating_create_directory_times_out",
    L"mtp_mutating_item_commands_time_out",
    L"mtp_writer_commit_times_out",
    L"mtp_menu_and_directory_size_time_out",
    L"mtp_reader_seek_contract",
    L"mtp_reader_streams_on_read_not_open",
    L"mtp_concurrency_is_serialized",
    L"mtp_backend_command_worker_is_reused",
    L"mtp_wpd_session_and_path_cache_reuse",
    L"mtp_wpd_cache_failure_reopens_session_and_refreshes_size",
    L"mtp_wpd_overwrite_occupancy_is_live_on_stale_path_cache",
    L"mtp_overwrite_refuses_occupant_replaced_before_delete",
    L"mtp_overwrite_refuses_occupant_replaced_during_upload",
    L"mtp_copy_overwrite_refuses_occupant_replaced_during_temp_copy",
    L"mtp_atomic_writer_offers_conditional_replace_only",
    L"mtp_direct_final_create_contract",
    L"mtp_overwrite_journal_generation_and_absent_cache_are_constant_cost",
    L"mtp_property_fetch_is_batched",
    L"mtp_public_writer_stages_until_commit",
    L"mtp_public_writer_and_reader_memory_is_bounded",
    L"mtp_overwrite_byte_verify_level_matches_capability",
    L"mtp_writer_overwrite_uses_temp_puid_swap",
    L"mtp_overwrite_temp_upload_failure_keeps_original_and_allows_retry",
    L"mtp_overwrite_empty_temp_puid_keeps_original_and_blocks_later_upload",
    L"mtp_overwrite_delete_original_failure_keeps_original_and_allows_retry",
    L"mtp_overwrite_journal_write_failure_aborts_before_upload",
    L"mtp_overwrite_journal_recovers_rename_temp_failure",
    L"mtp_overwrite_disconnect_preserves_competing_destination",
    L"mtp_r0c_exact_recovery_identity",
    L"mtp_overwrite_journal_destination_identity_mismatch_quarantines",
    L"mtp_overwrite_journal_replay_temp_cleanup_delete_failure_retries",
    L"mtp_overwrite_journal_without_temp_puid_quarantines_without_mutation",
    L"mtp_overwrite_journal_clears_completed_swap_without_temp",
    L"mtp_overwrite_never_duplicates_or_halfwrites",
    L"mtp_overwrite_journal_replay_rename_rejection_is_bounded",
    L"mtp_overwrite_verify_input_by_source_kind",
    L"mtp_copy_move_overwrite_uses_temp_puid_swap",
    L"mtp_rename_overwrite_uses_temp_puid_swap",
    L"mtp_copy_move_overwrite_temp_copy_failure_keeps_original_and_allows_retry",
    L"mtp_move_fallback_delete_source_failure_leaves_duplicate_and_reports_partial",
    L"mtp_transfer_cancel_is_prompt",
    L"mtp_batch_callbacks_report_item_indices",
    L"mtp_copy_from_device_accounting",
    L"mtp_copy_to_device_accounting",
    L"mtp_fake_backend_enumerate_read_and_capabilities",
    L"mtp_fake_backend_move_rejects_directory_transfer_fallback",
    L"mtp_fake_backend_mutations_roundtrip",
    L"mtp_fake_backend_readonly_configuration_blocks_mutations",
    L"mtp_fake_backend_injection_uses_isolated_instance",
    L"remote_s3_metadata_smoke",
    L"remote_s3_delete_missing",
};

std::atomic<uint32_t> g_windowsHelloVerifierCalls{0};

HRESULT TestWindowsHelloVerifier(HWND /*ownerWindow*/, std::wstring_view /*message*/) noexcept
{
    g_windowsHelloVerifierCalls.fetch_add(1u, std::memory_order_relaxed);
    return S_OK;
}

void Trace(std::wstring_view message) noexcept
{
    SelfTest::AppendSuiteTrace(SelfTest::SelfTestSuite::CompareDirectories, message);
    SelfTest::AppendSelfTestTrace(message);
}

void AppendCompareSelfTestTraceLine(std::wstring_view message) noexcept;

void AppendCaseResult(SelfTest::SelfTestSuiteResult& suite,
                      std::wstring_view name,
                      SelfTest::SelfTestCaseResult::Status status,
                      std::wstring_view reason = {}) noexcept
{
    std::wstring caseLine;
    caseLine.reserve(6 + name.size());
    caseLine.append(L"Case: ");
    caseLine.append(name);
    Trace(caseLine);

    SelfTest::AppendCaseResult(suite, name, status, reason, 0);
}

[[nodiscard]] bool EqualsIgnoreCase(std::wstring_view a, std::wstring_view b) noexcept
{
    if (a.size() != b.size())
    {
        return false;
    }

    for (size_t i = 0; i < a.size(); ++i)
    {
        if (std::towlower(a[i]) != std::towlower(b[i]))
        {
            return false;
        }
    }

    return true;
}

void AppendSkippedCompareCasesForSetupFailure(const SelfTest::SelfTestOptions& options, SelfTest::SelfTestSuiteResult& suite, std::wstring_view reason) noexcept
{
    for (const std::wstring_view name : kCompareCaseNames)
    {
        if (! SelfTest::CaseFilterMatches(options.caseFilter, name))
        {
            continue;
        }

        AppendCaseResult(suite, name, SelfTest::SelfTestCaseResult::Status::skipped, reason);
    }
}

[[nodiscard]] bool ContainsIgnoreCase(std::wstring_view text, std::wstring_view needle) noexcept
{
    if (needle.empty())
    {
        return true;
    }

    if (text.size() < needle.size())
    {
        return false;
    }

    for (size_t i = 0; i + needle.size() <= text.size(); ++i)
    {
        bool match = true;
        for (size_t j = 0; j < needle.size(); ++j)
        {
            if (std::towlower(text[i + j]) != std::towlower(needle[j]))
            {
                match = false;
                break;
            }
        }

        if (match)
        {
            return true;
        }
    }

    return false;
}

[[nodiscard]] std::wstring TrimWhitespace(std::wstring_view text) noexcept
{
    size_t start = 0;
    while (start < text.size())
    {
        const wchar_t ch = text[start];
        if (ch != L' ' && ch != L'\t' && ch != L'\r' && ch != L'\n')
        {
            break;
        }
        ++start;
    }

    size_t end = text.size();
    while (end > start)
    {
        const wchar_t ch = text[end - 1u];
        if (ch != L' ' && ch != L'\t' && ch != L'\r' && ch != L'\n')
        {
            break;
        }
        --end;
    }

    return std::wstring(text.substr(start, end - start));
}

[[nodiscard]] std::wstring GetEnvVarTrimmed(std::wstring_view name) noexcept
{
    if (name.empty())
    {
        return {};
    }

    std::wstring key(name);
    const DWORD required = GetEnvironmentVariableW(key.c_str(), nullptr, 0);
    if (required == 0)
    {
        return {};
    }

    std::wstring value;
    value.resize(required);
    const DWORD written = GetEnvironmentVariableW(key.c_str(), value.data(), required);
    if (written == 0 || written >= required)
    {
        return {};
    }

    value.resize(written);
    return TrimWhitespace(value);
}

void SecureClearAndFreeSecret(wil::unique_cotaskmem_string& secret) noexcept
{
    if (wchar_t* text = secret.get())
    {
        const size_t len = wcslen(text);
        if (len > 0)
        {
            SecureZeroMemory(text, len * sizeof(wchar_t));
        }
    }
    secret.reset();
}

[[nodiscard]] bool IsHostConnectionUiUnavailableHr(HRESULT hr) noexcept
{
    return hr == HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
}

[[nodiscard]] bool FailIfHostConnectionUiUnavailable(SelfTest::CaseState& state, HRESULT hr, std::wstring_view context) noexcept
{
    if (! IsHostConnectionUiUnavailableHr(hr))
    {
        return false;
    }

    // Selected host-dependent cases must have the application host, not an environment skip.
    state.Require(false,
                  std::format(L"{} requires initialized host connection UI; host returned ERROR_INVALID_WINDOW_HANDLE (hr=0x{:08X}).",
                              context,
                              static_cast<unsigned long>(hr)));
    return true;
}

struct PhaseCheckResult
{
    SelfTest::SelfTestCaseResult::Status status = SelfTest::SelfTestCaseResult::Status::skipped;
    std::wstring reason;
};

struct ResolvedRemoteProfile
{
    const Common::Settings::ConnectionProfile* profile = nullptr;
    std::wstring profileName;
    bool usedFallback = false;
};

[[nodiscard]] ResolvedRemoteProfile ResolveRemoteConnectionProfile(std::wstring_view envVarName,
                                                                   std::wstring_view defaultProfileName,
                                                                   std::wstring_view expectedPluginId) noexcept
{
    ResolvedRemoteProfile resolved{};
    const std::wstring overrideName = GetEnvVarTrimmed(envVarName);
    resolved.profileName            = ! overrideName.empty() ? overrideName : std::wstring(defaultProfileName);
    resolved.profile                = ConnectionProfileUtils::FindConnectionProfileByName(&g_settings, resolved.profileName);
    if (resolved.profile || ! overrideName.empty() || ! g_settings.connections)
    {
        return resolved;
    }

    for (const Common::Settings::ConnectionProfile& profile : g_settings.connections->items)
    {
        if (profile.name.empty() || profile.pluginId.empty() || ! EqualsIgnoreCase(profile.pluginId, expectedPluginId))
        {
            continue;
        }

        bool selfTestNamed = false;
        for (size_t i = 0; i + 8u <= profile.name.size(); ++i)
        {
            if (std::towlower(profile.name[i + 0u]) == L's' && std::towlower(profile.name[i + 1u]) == L'e' && std::towlower(profile.name[i + 2u]) == L'l' &&
                std::towlower(profile.name[i + 3u]) == L'f' && std::towlower(profile.name[i + 4u]) == L't' && std::towlower(profile.name[i + 5u]) == L'e' &&
                std::towlower(profile.name[i + 6u]) == L's' && std::towlower(profile.name[i + 7u]) == L't')
            {
                selfTestNamed = true;
                break;
            }
        }

        if (! selfTestNamed)
        {
            continue;
        }

        resolved.profile      = &profile;
        resolved.profileName  = profile.name;
        resolved.usedFallback = true;
        break;
    }

    return resolved;
}

[[nodiscard]] PhaseCheckResult CheckRemoteConnectionSecret(std::wstring_view protocolLabel,
                                                           std::wstring_view envVarName,
                                                           std::wstring_view defaultProfileName,
                                                           std::wstring_view expectedPluginId) noexcept
{
    const ResolvedRemoteProfile resolved               = ResolveRemoteConnectionProfile(envVarName, defaultProfileName, expectedPluginId);
    const std::wstring& profileName                    = resolved.profileName;
    const Common::Settings::ConnectionProfile* profile = resolved.profile;
    if (! profile)
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"{}: connection profile not found (set {} or create '{}').", protocolLabel, envVarName, defaultProfileName)};
    }

    if (profile->pluginId.empty() || ! EqualsIgnoreCase(profile->pluginId, expectedPluginId))
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped, .reason = std::format(L"{}: profile targets a different plugin.", protocolLabel)};
    }

    if (profile->authMode == Common::Settings::ConnectionAuthMode::Anonymous)
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped, .reason = std::format(L"{}: authMode=anonymous (no secret needed).", protocolLabel)};
    }

    if (profile->id.empty())
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped, .reason = std::format(L"{}: profile is missing a stable id.", protocolLabel)};
    }

    const bool bypassHello = g_settings.connections ? g_settings.connections->bypassWindowsHello : false;
    if (profile->requireWindowsHello && ! bypassHello)
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"{}: requireWindowsHello=true (enable bypassWindowsHello or disable the profile flag for automation).", protocolLabel)};
    }

    if (! profile->savePassword)
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"{}: savePassword=false (secret is not persisted).", protocolLabel)};
    }

    HostConnectionSecretKind kind = HOST_CONNECTION_SECRET_PASSWORD;
    if (profile->authMode == Common::Settings::ConnectionAuthMode::SshKey)
    {
        kind = HOST_CONNECTION_SECRET_SSH_KEY_PASSPHRASE;
    }
    else if (profile->authMode == Common::Settings::ConnectionAuthMode::OAuth2Pkce)
    {
        kind = HOST_CONNECTION_SECRET_OAUTH_REFRESH_TOKEN;
    }

    wil::com_ptr<IHostConnections> hostConnections;
    const HRESULT hrQI = GetHostServices()->QueryInterface(IID_PPV_ARGS(hostConnections.addressof()));
    if (FAILED(hrQI) || ! hostConnections)
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::failed,
                .reason = std::format(L"{}: missing IHostConnections. hr=0x{:08X}", protocolLabel, static_cast<unsigned long>(hrQI))};
    }

    wil::unique_cotaskmem_string secret;
    const HRESULT hrSecret = hostConnections->GetConnectionSecret(profileName.c_str(), kind, nullptr, secret.put());
    if (hrSecret == HRESULT_FROM_WIN32(ERROR_NOT_FOUND))
    {
        SecureClearAndFreeSecret(secret);
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped, .reason = std::format(L"{}: secret not found.", protocolLabel)};
    }

    if (FAILED(hrSecret))
    {
        SecureClearAndFreeSecret(secret);
        if (IsHostConnectionUiUnavailableHr(hrSecret))
        {
            return {.status = SelfTest::SelfTestCaseResult::Status::failed,
                    .reason = std::format(
                        L"{}: required test host unavailable for GetConnectionSecret. hr=0x{:08X}", protocolLabel, static_cast<unsigned long>(hrSecret))};
        }

        return {.status = SelfTest::SelfTestCaseResult::Status::failed,
                .reason = std::format(L"{}: GetConnectionSecret failed. hr=0x{:08X}", protocolLabel, static_cast<unsigned long>(hrSecret))};
    }

    SecureClearAndFreeSecret(secret);
    return {.status = SelfTest::SelfTestCaseResult::Status::passed};
}

[[nodiscard]] std::wstring NormalizePluginPathForSelfTest(std::wstring_view rawPath) noexcept
{
    std::wstring path = TrimWhitespace(rawPath);
    for (wchar_t& ch : path)
    {
        if (ch == L'\\')
        {
            ch = L'/';
        }
    }

    while (path.size() > 1u && path.back() == L'/')
    {
        path.pop_back();
    }

    return path;
}

[[nodiscard]] PhaseCheckResult CheckRemoteConnectionSandbox(std::wstring_view protocolLabel,
                                                            std::wstring_view envVarName,
                                                            std::wstring_view defaultProfileName,
                                                            std::wstring_view expectedPluginId) noexcept
{
    const ResolvedRemoteProfile resolved               = ResolveRemoteConnectionProfile(envVarName, defaultProfileName, expectedPluginId);
    const Common::Settings::ConnectionProfile* profile = resolved.profile;
    if (! profile)
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"{}: connection profile not found (set {} or create '{}').", protocolLabel, envVarName, defaultProfileName)};
    }

    if (profile->pluginId.empty() || ! EqualsIgnoreCase(profile->pluginId, expectedPluginId))
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped, .reason = std::format(L"{}: profile targets a different plugin.", protocolLabel)};
    }

    const std::wstring initialPath = NormalizePluginPathForSelfTest(profile->initialPath);
    if (initialPath.empty() || initialPath[0] != L'/')
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"{}: HARD REQUIREMENT: initialPath must be an absolute plugin path (starting with '/').", protocolLabel)};
    }

    if (initialPath == L"/")
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"{}: HARD REQUIREMENT: initialPath must point to a dedicated selftest folder/prefix (not '/').", protocolLabel)};
    }

    if (ContainsIgnoreCase(initialPath, L"/@conn:"))
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(L"{}: HARD REQUIREMENT: initialPath must not include the host-reserved '/@conn:' prefix.", protocolLabel)};
    }

    size_t segmentCount = 0;
    std::wstring_view soleSegment;
    for (size_t i = 0; i < initialPath.size();)
    {
        while (i < initialPath.size() && initialPath[i] == L'/')
        {
            ++i;
        }

        const size_t start = i;
        while (i < initialPath.size() && initialPath[i] != L'/')
        {
            ++i;
        }

        if (i == start)
        {
            continue;
        }

        const std::wstring_view segment = std::wstring_view(initialPath).substr(start, i - start);
        if (segment == L"." || segment == L"..")
        {
            return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                    .reason = std::format(L"{}: HARD REQUIREMENT: initialPath must not contain '.' or '..' segments.", protocolLabel)};
        }

        ++segmentCount;
        if (segmentCount == 1u)
        {
            soleSegment = segment;
        }
    }

    const bool isS3 = EqualsIgnoreCase(expectedPluginId, kBuiltinS3FileSystemId);
    if (isS3 && segmentCount < 2)
    {
        const bool bucketRootIsSelfTestOnly = segmentCount == 1u && ContainsIgnoreCase(soleSegment, L"selftest");
        if (bucketRootIsSelfTestOnly)
        {
            return {.status = SelfTest::SelfTestCaseResult::Status::passed};
        }

        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason = std::format(
                    L"{}: HARD REQUIREMENT: initialPath must include a bucket and a dedicated selftest prefix (e.g. '/bucket/red-salamander-selftest'), "
                    L"or use a dedicated selftest bucket root whose bucket name includes 'selftest'.",
                    protocolLabel)};
    }

    if (! ContainsIgnoreCase(initialPath, L"selftest"))
    {
        return {.status = SelfTest::SelfTestCaseResult::Status::skipped,
                .reason =
                    std::format(L"{}: HARD REQUIREMENT: initialPath must include 'selftest' (case-insensitive) to prove it is test-only.", protocolLabel)};
    }

    return {.status = SelfTest::SelfTestCaseResult::Status::passed};
}

using CreateFactoryFunc                = HRESULT(__stdcall*)(REFIID, const FactoryOptions*, IHost*, const wchar_t*, void**);
using GetConfigurationSchemaFunc       = HRESULT(__stdcall*)(REFIID, const wchar_t*, const char**);
using CreateMtpForSelfTestFunc         = HRESULT(__stdcall*)(REFIID, const FactoryOptions*, IHost*, const char*, void**);
using CreateMtpWpdCacheForSelfTestFunc = HRESULT(__stdcall*)(REFIID, const FactoryOptions*, IHost*, const char*, void**);
using PluginShutdownFunc               = void(__stdcall*)();
using PluginCanUnloadNowFunc           = BOOL(__stdcall*)();

struct CreatedFileSystemInstance
{
    wil::unique_hmodule module;
    wil::com_ptr<IFileSystem> fileSystem;

    CreatedFileSystemInstance()                                            = default;
    CreatedFileSystemInstance(const CreatedFileSystemInstance&)            = delete;
    CreatedFileSystemInstance& operator=(const CreatedFileSystemInstance&) = delete;
    CreatedFileSystemInstance(CreatedFileSystemInstance&&)                 = default;
    CreatedFileSystemInstance& operator=(CreatedFileSystemInstance&&)      = default;
};

[[nodiscard]] const FileSystemPluginManager::PluginEntry* FindFileSystemPluginById(std::wstring_view pluginId) noexcept
{
    return FileSystemPluginManager::GetInstance().FindPluginById(pluginId);
}

[[nodiscard]] HRESULT TryCreateFileSystemInstance(std::wstring_view pluginId, std::wstring_view instanceContext, CreatedFileSystemInstance& out) noexcept
{
    out = {};

    const FileSystemPluginManager::PluginEntry* entry = FindFileSystemPluginById(pluginId);
    if (! entry || entry->id.empty() || entry->disabled || ! entry->loadable || entry->path.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    wil::unique_hmodule module(LoadLibraryExW(entry->path.c_str(), nullptr, LOAD_WITH_ALTERED_SEARCH_PATH));
    if (! module)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(GetProcAddress(module.get(), "RedSalamanderCreate"));
#pragma warning(pop)
    if (! createFactory)
    {
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

    wil::com_ptr<IFileSystem> fileSystem;
    const std::wstring requestedPluginId = entry->factoryPluginId.empty() ? entry->id : entry->factoryPluginId;
    if (requestedPluginId.empty())
    {
        return E_INVALIDARG;
    }
    const HRESULT createHr = createFactory(__uuidof(IFileSystem), &options, GetHostServices(), requestedPluginId.c_str(), fileSystem.put_void());

    if (FAILED(createHr) || ! fileSystem)
    {
        return createHr;
    }

    wil::com_ptr<IInformations> informations;
    const HRESULT qiInfos = fileSystem->QueryInterface(__uuidof(IInformations), informations.put_void());
    if (FAILED(qiInfos) || ! informations)
    {
        return qiInfos;
    }

    if (entry->informations)
    {
        const char* configuration = nullptr;
        static_cast<void>(entry->informations->GetConfiguration(&configuration));
        if (configuration && configuration[0] != '\0')
        {
            static_cast<void>(informations->SetConfiguration(configuration));
        }
    }

    if (! instanceContext.empty())
    {
        wil::com_ptr<IFileSystemInitialize> initializer;
        const HRESULT qiInit = fileSystem->QueryInterface(__uuidof(IFileSystemInitialize), initializer.put_void());
        if (FAILED(qiInit) || ! initializer)
        {
            return qiInit;
        }

        std::wstring contextText(instanceContext);
        const HRESULT initHr = initializer->Initialize(contextText.c_str(), nullptr);
        if (FAILED(initHr))
        {
            return initHr;
        }
    }

    out.module     = std::move(module);
    out.fileSystem = std::move(fileSystem);
    return S_OK;
}

[[nodiscard]] HRESULT TryCreateFileSystemInstanceWithHost(std::wstring_view pluginId,
                                                          IHost* host,
                                                          std::wstring_view instanceContext,
                                                          CreatedFileSystemInstance& out) noexcept
{
    out = {};

    const FileSystemPluginManager::PluginEntry* entry = FindFileSystemPluginById(pluginId);
    if (! entry || entry->id.empty() || entry->disabled || ! entry->loadable || entry->path.empty())
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    wil::unique_hmodule module(LoadLibraryExW(entry->path.c_str(), nullptr, LOAD_WITH_ALTERED_SEARCH_PATH));
    if (! module)
    {
        return HRESULT_FROM_WIN32(GetLastError());
    }

#pragma warning(push)
#pragma warning(disable : 4191) // unsafe conversion from FARPROC
    const auto createFactory = reinterpret_cast<CreateFactoryFunc>(GetProcAddress(module.get(), "RedSalamanderCreate"));
#pragma warning(pop)
    if (! createFactory)
    {
        return HRESULT_FROM_WIN32(ERROR_PROC_NOT_FOUND);
    }

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

    wil::com_ptr<IFileSystem> fileSystem;
    const std::wstring requestedPluginId = entry->factoryPluginId.empty() ? entry->id : entry->factoryPluginId;
    if (requestedPluginId.empty())
    {
        return E_INVALIDARG;
    }
    const HRESULT createHr = createFactory(__uuidof(IFileSystem), &options, host, requestedPluginId.c_str(), fileSystem.put_void());

    if (FAILED(createHr) || ! fileSystem)
    {
        return createHr;
    }

    wil::com_ptr<IInformations> informations;
    const HRESULT qiInfos = fileSystem->QueryInterface(__uuidof(IInformations), informations.put_void());
    if (FAILED(qiInfos) || ! informations)
    {
        return qiInfos;
    }

    if (entry->informations)
    {
        const char* configuration = nullptr;
        static_cast<void>(entry->informations->GetConfiguration(&configuration));
        if (configuration && configuration[0] != '\0')
        {
            static_cast<void>(informations->SetConfiguration(configuration));
        }
    }

    if (! instanceContext.empty())
    {
        wil::com_ptr<IFileSystemInitialize> initializer;
        const HRESULT qiInit = fileSystem->QueryInterface(__uuidof(IFileSystemInitialize), initializer.put_void());
        if (FAILED(qiInit) || ! initializer)
        {
            return qiInit;
        }

        std::wstring contextText(instanceContext);
        const HRESULT initHr = initializer->Initialize(contextText.c_str(), nullptr);
        if (FAILED(initHr))
        {
            return initHr;
        }
    }

    out.module     = std::move(module);
    out.fileSystem = std::move(fileSystem);
    return S_OK;
}

[[nodiscard]] HRESULT TryCreateFakeMtpFileSystemInstance(std::string_view fakeBackendJsonUtf8,
                                                         std::string_view configurationJsonUtf8,
                                                         std::wstring_view rootPath,
                                                         CreatedFileSystemInstance& out) noexcept
{
    out = {};

    wil::unique_hmodule module;
    FARPROC createAddress = nullptr;
    const HRESULT loadHr  = SelfTest::LoadMtpPluginSelfTestExport("RedSalamanderMtpCreateForSelfTest", module, createAddress);
    if (FAILED(loadHr))
    {
        return loadHr;
    }
#pragma warning(push)
#pragma warning(disable : 4191) // GetProcAddress result is validated and cast to the named self-test ABI.
    const auto createForSelfTest = reinterpret_cast<CreateMtpForSelfTestFunc>(createAddress);
#pragma warning(pop)

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

    wil::com_ptr<IFileSystem> fileSystem;
    const std::string fakeBackendJson(fakeBackendJsonUtf8);
    const HRESULT createHr = createForSelfTest(__uuidof(IFileSystem), &options, GetHostServices(), fakeBackendJson.c_str(), fileSystem.put_void());
    if (FAILED(createHr) || ! fileSystem)
    {
        return createHr;
    }

    if (! configurationJsonUtf8.empty())
    {
        wil::com_ptr<IInformations> informations;
        const HRESULT qiInfos = fileSystem->QueryInterface(__uuidof(IInformations), informations.put_void());
        if (FAILED(qiInfos) || ! informations)
        {
            return qiInfos;
        }

        const std::string configuration(configurationJsonUtf8);
        const HRESULT configHr = informations->SetConfiguration(configuration.c_str());
        if (FAILED(configHr))
        {
            return configHr;
        }
    }

    if (! rootPath.empty())
    {
        wil::com_ptr<IFileSystemInitialize> initializer;
        const HRESULT qiInit = fileSystem->QueryInterface(__uuidof(IFileSystemInitialize), initializer.put_void());
        if (FAILED(qiInit) || ! initializer)
        {
            return qiInit;
        }

        std::wstring root(rootPath);
        const HRESULT initHr = initializer->Initialize(root.c_str(), nullptr);
        if (FAILED(initHr))
        {
            return initHr;
        }
    }

    out.module     = std::move(module);
    out.fileSystem = std::move(fileSystem);
    return S_OK;
}

[[nodiscard]] HRESULT TryCreateWpdCacheMtpFileSystemInstance(std::string_view backendJsonUtf8,
                                                             std::string_view configurationJsonUtf8,
                                                             std::wstring_view rootPath,
                                                             CreatedFileSystemInstance& out) noexcept
{
    out = {};

    wil::unique_hmodule module;
    FARPROC createAddress = nullptr;
    const HRESULT loadHr  = SelfTest::LoadMtpPluginSelfTestExport("RedSalamanderMtpCreateWpdCacheForSelfTest", module, createAddress);
    if (FAILED(loadHr))
    {
        return loadHr;
    }
#pragma warning(push)
#pragma warning(disable : 4191) // GetProcAddress result is validated and cast to the named self-test ABI.
    const auto createForSelfTest = reinterpret_cast<CreateMtpWpdCacheForSelfTestFunc>(createAddress);
#pragma warning(pop)

    FactoryOptions options{};
    options.debugLevel = DEBUG_LEVEL_NONE;

    wil::com_ptr<IFileSystem> fileSystem;
    const std::string backendJson(backendJsonUtf8);
    const HRESULT createHr = createForSelfTest(__uuidof(IFileSystem), &options, GetHostServices(), backendJson.c_str(), fileSystem.put_void());
    if (FAILED(createHr) || ! fileSystem)
    {
        return createHr;
    }

    if (! configurationJsonUtf8.empty())
    {
        wil::com_ptr<IInformations> informations;
        const HRESULT qiInfos = fileSystem->QueryInterface(__uuidof(IInformations), informations.put_void());
        if (FAILED(qiInfos) || ! informations)
        {
            return qiInfos;
        }

        const std::string configuration(configurationJsonUtf8);
        const HRESULT configHr = informations->SetConfiguration(configuration.c_str());
        if (FAILED(configHr))
        {
            return configHr;
        }
    }

    if (! rootPath.empty())
    {
        wil::com_ptr<IFileSystemInitialize> initializer;
        const HRESULT qiInit = fileSystem->QueryInterface(__uuidof(IFileSystemInitialize), initializer.put_void());
        if (FAILED(qiInit) || ! initializer)
        {
            return qiInit;
        }

        std::wstring root(rootPath);
        const HRESULT initHr = initializer->Initialize(root.c_str(), nullptr);
        if (FAILED(initHr))
        {
            return initHr;
        }
    }

    out.module     = std::move(module);
    out.fileSystem = std::move(fileSystem);
    return S_OK;
}

class BlockingConnectionManagerHost final : public IHost, public IHostConnections
{
public:
    BlockingConnectionManagerHost()                                                = default;
    BlockingConnectionManagerHost(const BlockingConnectionManagerHost&)            = delete;
    BlockingConnectionManagerHost(BlockingConnectionManagerHost&&)                 = delete;
    BlockingConnectionManagerHost& operator=(const BlockingConnectionManagerHost&) = delete;
    BlockingConnectionManagerHost& operator=(BlockingConnectionManagerHost&&)      = delete;
    ~BlockingConnectionManagerHost()                                               = default;

    void PrepareShowConnectionManagerResult(std::wstring connectionName, HRESULT result = S_OK) noexcept
    {
        std::lock_guard lock(_mutex);
        _connectionName = std::move(connectionName);
        _result         = result;
        _entered        = false;
        _releaseShow    = false;
    }

    [[nodiscard]] bool WaitForShowConnectionManagerCall(std::chrono::milliseconds timeout) noexcept
    {
        std::unique_lock lock(_mutex);
        return _cv.wait_for(lock, timeout, [this]() noexcept { return _entered; });
    }

    void ReleaseShowConnectionManager() noexcept
    {
        {
            std::lock_guard lock(_mutex);
            _releaseShow = true;
        }
        _cv.notify_all();
    }

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (! ppvObject)
        {
            return E_POINTER;
        }

        *ppvObject = nullptr;
        if (riid == __uuidof(IUnknown) || riid == __uuidof(IHost))
        {
            *ppvObject = static_cast<IHost*>(this);
        }
        else if (riid == __uuidof(IHostConnections))
        {
            *ppvObject = static_cast<IHostConnections*>(this);
        }
        else
        {
            return E_NOINTERFACE;
        }

        AddRef();
        return S_OK;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return static_cast<ULONG>(++_refCount);
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG refCount = static_cast<ULONG>(--_refCount);
        if (refCount == 0)
        {
            delete this;
        }
        return refCount;
    }

    HRESULT STDMETHODCALLTYPE ShowConnectionManager(const HostConnectionManagerRequest* request, HostConnectionManagerResult* result) noexcept override
    {
        if (! request || ! result)
        {
            return E_POINTER;
        }

        result->sizeBytes      = sizeof(HostConnectionManagerResult);
        result->connectionName = nullptr;

        std::wstring connectionName;
        HRESULT showResult = E_FAIL;
        {
            std::unique_lock lock(_mutex);
            _entered = true;
            _cv.notify_all();
            _cv.wait(lock, [this]() noexcept { return _releaseShow; });
            _releaseShow   = false;
            connectionName = _connectionName;
            showResult     = _result;
        }

        if (showResult != S_OK)
        {
            return showResult;
        }

        const size_t bytes = (connectionName.size() + 1u) * sizeof(wchar_t);
        auto* allocated    = static_cast<wchar_t*>(CoTaskMemAlloc(bytes));
        if (! allocated)
        {
            return E_OUTOFMEMORY;
        }

        memcpy(allocated, connectionName.c_str(), bytes);
        result->connectionName = allocated;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetConnectionJsonUtf8(const wchar_t*, char**) noexcept override
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    HRESULT STDMETHODCALLTYPE GetConnectionSecret(const wchar_t*, HostConnectionSecretKind, HWND, wchar_t**) noexcept override
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
    }

    HRESULT STDMETHODCALLTYPE PromptForConnectionSecret(const wchar_t*, HostConnectionSecretKind, HWND, wchar_t**) noexcept override
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    HRESULT STDMETHODCALLTYPE ClearCachedConnectionSecret(const wchar_t*, HostConnectionSecretKind) noexcept override
    {
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE UpgradeFtpAnonymousToPassword(const wchar_t*, HWND) noexcept override
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    HRESULT STDMETHODCALLTYPE SetConnectionSecret(const wchar_t*, HostConnectionSecretKind, const wchar_t*, BOOL) noexcept override
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

    HRESULT STDMETHODCALLTYPE DeleteConnectionSecret(const wchar_t*, HostConnectionSecretKind, BOOL) noexcept override
    {
        return HRESULT_FROM_WIN32(ERROR_NOT_SUPPORTED);
    }

private:
    std::atomic_ulong _refCount{1};
    std::mutex _mutex;
    std::condition_variable _cv;
    std::wstring _connectionName;
    HRESULT _result   = S_OK;
    bool _entered     = false;
    bool _releaseShow = false;
};

struct NavigationMenuCallbackProbe final : INavigationMenuCallback
{
    NavigationMenuCallbackProbe()                                              = default;
    NavigationMenuCallbackProbe(const NavigationMenuCallbackProbe&)            = delete;
    NavigationMenuCallbackProbe(NavigationMenuCallbackProbe&&)                 = delete;
    NavigationMenuCallbackProbe& operator=(const NavigationMenuCallbackProbe&) = delete;
    NavigationMenuCallbackProbe& operator=(NavigationMenuCallbackProbe&&)      = delete;
    ~NavigationMenuCallbackProbe()                                             = default;

    HRESULT STDMETHODCALLTYPE NavigationMenuRequestNavigate(const wchar_t* path, void* cookie) noexcept override
    {
        std::lock_guard lock(mutex);
        lastPath   = path ? path : L"";
        lastCookie = cookie;
        ++callCount;
        return S_OK;
    }

    [[nodiscard]] unsigned int GetCallCount() const noexcept
    {
        std::lock_guard lock(mutex);
        return callCount;
    }

    [[nodiscard]] std::wstring GetLastPath() const
    {
        std::lock_guard lock(mutex);
        return lastPath;
    }

    [[nodiscard]] void* GetLastCookie() const noexcept
    {
        std::lock_guard lock(mutex);
        return lastCookie;
    }

    void Reset() noexcept
    {
        std::lock_guard lock(mutex);
        callCount = 0;
        lastPath.clear();
        lastCookie = nullptr;
    }

    mutable std::mutex mutex;
    unsigned int callCount = 0;
    std::wstring lastPath;
    void* lastCookie = nullptr;
};

[[nodiscard]] std::wstring MakeGuidText() noexcept
{
    std::wstring id;
    return SUCCEEDED(Common::Settings::CreateConnectionProfileId(id)) ? id : std::wstring{};
}

[[nodiscard]] std::wstring MakeExtendedPathForCompareSelfTest(const std::filesystem::path& inputPath)
{
    std::wstring normalized = inputPath.native();
    std::replace(normalized.begin(), normalized.end(), L'/', L'\\');
    if (normalized.empty())
    {
        normalized = L".";
    }

    if (normalized.rfind(L"\\\\?\\", 0) != 0)
    {
        const DWORD required = ::GetFullPathNameW(normalized.c_str(), 0, nullptr, nullptr);
        if (required != 0)
        {
            std::wstring absolute(static_cast<size_t>(required) + 1u, L'\0');
            const DWORD written = ::GetFullPathNameW(normalized.c_str(), static_cast<DWORD>(absolute.size()), absolute.data(), nullptr);
            if (written != 0)
            {
                absolute.resize(static_cast<size_t>(written));
                normalized = std::move(absolute);
            }
        }
    }

    if (normalized.rfind(L"\\\\?\\", 0) == 0)
    {
        return normalized;
    }
    if (normalized.rfind(L"\\\\", 0) == 0)
    {
        return std::wstring(L"\\\\?\\UNC\\") + normalized.substr(2u);
    }
    return std::wstring(L"\\\\?\\") + normalized;
}

[[nodiscard]] bool ExtendedDirectoryExistsForCompareSelfTest(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        return false;
    }

    const std::wstring extendedPath = MakeExtendedPathForCompareSelfTest(path);
    const DWORD attributes          = ::GetFileAttributesW(extendedPath.c_str());
    return attributes != INVALID_FILE_ATTRIBUTES && (attributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
}

[[nodiscard]] bool EnsureExtendedDirectoryForCompareSelfTest(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        return false;
    }

    if (ExtendedDirectoryExistsForCompareSelfTest(path))
    {
        return true;
    }

    const std::filesystem::path parent = path.parent_path();
    if (! parent.empty() && parent != path && ! ExtendedDirectoryExistsForCompareSelfTest(parent) && ! EnsureExtendedDirectoryForCompareSelfTest(parent))
    {
        return false;
    }

    const std::wstring extendedPath = MakeExtendedPathForCompareSelfTest(path);
    if (::CreateDirectoryW(extendedPath.c_str(), nullptr) != 0)
    {
        return true;
    }

    return ::GetLastError() == ERROR_ALREADY_EXISTS && ExtendedDirectoryExistsForCompareSelfTest(path);
}

[[nodiscard]] bool WriteTextFileExtendedForCompareSelfTest(const std::filesystem::path& path, std::string_view text) noexcept
{
    if (path.empty())
    {
        return false;
    }

    if (path.has_parent_path() && ! EnsureExtendedDirectoryForCompareSelfTest(path.parent_path()))
    {
        return false;
    }

    const std::wstring extendedPath = MakeExtendedPathForCompareSelfTest(path);
    wil::unique_handle file(::CreateFileW(extendedPath.c_str(), GENERIC_WRITE, FILE_SHARE_READ, nullptr, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr));
    if (! file)
    {
        return false;
    }

    DWORD written = 0u;
    if (! text.empty() &&
        (text.size() > (std::numeric_limits<DWORD>::max)() || ::WriteFile(file.get(), text.data(), static_cast<DWORD>(text.size()), &written, nullptr) == 0 ||
         static_cast<size_t>(written) != text.size()))
    {
        return false;
    }

    static_cast<void>(::FlushFileBuffers(file.get()));
    return true;
}

[[nodiscard]] bool SetFileLastWriteTime(const std::filesystem::path& path, const FILETIME& lastWriteTime) noexcept
{
    wil::unique_handle file(::CreateFileW(
        path.c_str(), FILE_WRITE_ATTRIBUTES, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    if (! file)
    {
        return false;
    }

    return ::SetFileTime(file.get(), nullptr, nullptr, &lastWriteTime) != 0;
}

struct ObservedFileMetadata final
{
    unsigned long attributes = 0u;
    int64_t creationTime     = 0;
    int64_t lastAccessTime   = 0;
    int64_t lastWriteTime    = 0;
    int64_t changeTime       = 0;
    int64_t endOfFile        = 0;
    int64_t allocationSize   = 0;
};

[[nodiscard]] bool TryReadObservedFileMetadata(const std::filesystem::path& path, ObservedFileMetadata& outMetadata) noexcept
{
    outMetadata = {};

    wil::unique_handle file(::CreateFileW(path.c_str(),
                                          FILE_READ_ATTRIBUTES,
                                          FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                          nullptr,
                                          OPEN_EXISTING,
                                          FILE_FLAG_BACKUP_SEMANTICS,
                                          nullptr));
    if (! file)
    {
        return false;
    }

    FILE_BASIC_INFO basic{};
    if (::GetFileInformationByHandleEx(file.get(), FileBasicInfo, &basic, sizeof(basic)) == 0)
    {
        return false;
    }

    FILE_STANDARD_INFO standard{};
    if (::GetFileInformationByHandleEx(file.get(), FileStandardInfo, &standard, sizeof(standard)) == 0)
    {
        return false;
    }

    outMetadata.attributes     = (basic.FileAttributes != 0u) ? basic.FileAttributes : GetFileAttributesW(path.c_str());
    outMetadata.creationTime   = basic.CreationTime.QuadPart;
    outMetadata.lastAccessTime = basic.LastAccessTime.QuadPart;
    outMetadata.lastWriteTime  = basic.LastWriteTime.QuadPart;
    outMetadata.changeTime     = basic.ChangeTime.QuadPart;
    outMetadata.endOfFile      = standard.EndOfFile.QuadPart;
    outMetadata.allocationSize = standard.AllocationSize.QuadPart;
    return true;
}

[[nodiscard]] std::vector<SqliteIndexStore::ImportedEntry> BuildSyntheticSqliteEntries(const std::filesystem::path& rootPath, const size_t entryCount) noexcept
{
    constexpr uint64_t kBaseTimestamp = 133838640000000000ull;

    std::vector<SqliteIndexStore::ImportedEntry> entries;
    entries.reserve(entryCount);
    for (size_t index = 0; index < entryCount; ++index)
    {
        const std::wstring name              = std::format(L"entry_{:05}.txt", index);
        const std::filesystem::path fullPath = rootPath / name;
        const uint64_t timestamp             = kBaseTimestamp + static_cast<uint64_t>(index) * 10'000ull;
        entries.push_back({
            .fileIdLow           = static_cast<uint64_t>(index + 1u),
            .fileIdHigh          = 0u,
            .parentIdLow         = 0u,
            .parentIdHigh        = 0u,
            .fullPath            = fullPath.wstring(),
            .name                = name,
            .attributes          = FILE_ATTRIBUTE_ARCHIVE,
            .sizeBytes           = 4096u + static_cast<uint64_t>(index % 97u),
            .writeTime100ns      = timestamp,
            .creationTime100ns   = timestamp,
            .lastAccessTime100ns = timestamp,
            .changeTime100ns     = timestamp,
            .allocationSize      = 4096u,
        });
    }

    return entries;
}

[[nodiscard]] bool PrepareSqliteMaintenanceStore(const std::filesystem::path& caseRoot,
                                                 const std::filesystem::path& databasePath,
                                                 SqliteIndexStore::StoreInfo& outInfo,
                                                 std::wstring& outError,
                                                 const size_t largeEntryCount         = 2048u,
                                                 const size_t compactedEntryCount     = 24u,
                                                 const bool materializeCompactedFiles = false) noexcept
{
    outInfo = {};
    outError.clear();

    SqliteIndexStore::StoreInfo bootstrapInfo{};
    HRESULT hr = SqliteIndexStore::EnsureBootstrap(databasePath.wstring(), &bootstrapInfo);
    if (FAILED(hr))
    {
        outError = std::format(L"SqliteIndexStore::EnsureBootstrap failed. hr=0x{:08X}", static_cast<unsigned long>(hr));
        return false;
    }

    SqliteIndexStore::ReplaceVolumeRequest largeRequest{};
    largeRequest.rootPath       = caseRoot.wstring();
    largeRequest.fileSystemKind = LocalSearchIndexCore::FileSystemKind::Ntfs;
    largeRequest.journalId      = 11u;
    largeRequest.nextUsn        = 100u;
    largeRequest.state          = SqliteIndexStore::kVolumeStateReady;
    largeRequest.entries        = BuildSyntheticSqliteEntries(caseRoot, largeEntryCount);

    SqliteIndexStore::ReplaceVolumeResult replaceResult{};
    hr = SqliteIndexStore::ReplaceVolume(databasePath.wstring(), largeRequest, &replaceResult);
    if (FAILED(hr))
    {
        outError = std::format(L"Initial ReplaceVolume failed. hr=0x{:08X}", static_cast<unsigned long>(hr));
        return false;
    }

    SqliteIndexStore::ReplaceVolumeRequest compactedRequest{};
    compactedRequest.rootPath       = caseRoot.wstring();
    compactedRequest.fileSystemKind = LocalSearchIndexCore::FileSystemKind::Ntfs;
    compactedRequest.journalId      = 12u;
    compactedRequest.nextUsn        = 200u;
    compactedRequest.state          = SqliteIndexStore::kVolumeStateReady;
    compactedRequest.entries        = BuildSyntheticSqliteEntries(caseRoot, compactedEntryCount);

    hr = SqliteIndexStore::ReplaceVolume(databasePath.wstring(), compactedRequest, &replaceResult);
    if (FAILED(hr))
    {
        outError = std::format(L"Compacted ReplaceVolume failed. hr=0x{:08X}", static_cast<unsigned long>(hr));
        return false;
    }

    if (materializeCompactedFiles)
    {
        for (const auto& entry : compactedRequest.entries)
        {
            if (! SelfTest::WriteTextFile(entry.fullPath, "sqlite maintenance parity"))
            {
                outError = std::format(L"Failed to materialize '{}'.", entry.fullPath);
                return false;
            }
        }
    }

    hr = SqliteIndexStore::InspectStore(databasePath.wstring(), outInfo);
    if (FAILED(hr))
    {
        outError = std::format(L"SqliteIndexStore::InspectStore failed. hr=0x{:08X}", static_cast<unsigned long>(hr));
        return false;
    }

    if (outInfo.freelistPageCount == 0u)
    {
        outError = std::format(L"Expected a fragmented SQLite store before maintenance, but freelistPageCount was {}.", outInfo.freelistPageCount);
        return false;
    }

    return true;
}

[[nodiscard]] bool OpenSqliteWalSeedConnection(const std::filesystem::path& databasePath, sqlite3*& outConnection, std::wstring& outError) noexcept
{
    outConnection = nullptr;
    outError.clear();

    sqlite3* rawDb               = nullptr;
    const std::u8string utf8Path = databasePath.u8string();
    const int openResult = sqlite3_open_v2(reinterpret_cast<const char*>(utf8Path.c_str()), &rawDb, SQLITE_OPEN_READWRITE | SQLITE_OPEN_NOMUTEX, nullptr);
    if (openResult != SQLITE_OK)
    {
        const auto* message = (rawDb != nullptr) ? static_cast<const wchar_t*>(sqlite3_errmsg16(rawDb)) : nullptr;
        outError            = std::format(
            L"sqlite3_open_v2 failed for '{}': code={} message='{}'", databasePath.wstring(), openResult, (message != nullptr) ? message : L"<unknown>");
        if (rawDb != nullptr)
        {
            static_cast<void>(sqlite3_close(rawDb));
        }
        return false;
    }

    bool keepOpen       = false;
    const auto closeRaw = wil::scope_exit([&]() noexcept
    {
        if (! keepOpen && rawDb != nullptr)
        {
            static_cast<void>(sqlite3_close(rawDb));
        }
    });

    char* errorText                        = nullptr;
    constexpr std::string_view kWalSeedSql = "PRAGMA journal_mode=WAL;"
                                             "PRAGMA wal_autocheckpoint=0;"
                                             "BEGIN IMMEDIATE;"
                                             "INSERT INTO meta(key, value) VALUES('selftest_wal_seed', '1') "
                                             "ON CONFLICT(key) DO UPDATE SET value = excluded.value;"
                                             "COMMIT;";
    const int sqliteResult                 = sqlite3_exec(rawDb, kWalSeedSql.data(), nullptr, nullptr, &errorText);
    const auto freeError                   = wil::scope_exit([&]() noexcept
    {
        if (errorText != nullptr)
        {
            sqlite3_free(errorText);
        }
    });

    if (sqliteResult != SQLITE_OK)
    {
        static_cast<void>(sqlite3_exec(rawDb, "ROLLBACK;", nullptr, nullptr, nullptr));
        std::wstring message;
        if (errorText != nullptr)
        {
            message = Common::Strings::Utf16FromUtf8ReplacingInvalid(errorText);
        }
        if (message.empty())
        {
            const auto* fallback = static_cast<const wchar_t*>(sqlite3_errmsg16(rawDb));
            message              = (fallback != nullptr) ? std::wstring(fallback) : std::wstring(L"<unknown>");
        }

        outError = std::format(L"sqlite3_exec WAL seed failed for '{}': code={} message='{}'", databasePath.wstring(), sqliteResult, message);
        return false;
    }

    keepOpen      = true;
    outConnection = rawDb;
    return true;
}

[[nodiscard]] wil::com_ptr<IFileSystem> GetSelfTestFileSystem(std::wstring_view pluginId) noexcept
{
    wil::com_ptr<IFileSystem> fileSystem = SelfTest::GetFileSystem(pluginId);
    if (fileSystem)
    {
        return fileSystem;
    }

    FileSystemPluginManager& pluginManager = FileSystemPluginManager::GetInstance();
    if (FAILED(pluginManager.EnablePlugin(pluginId, g_settings)))
    {
        return {};
    }

    return SelfTest::GetFileSystem(pluginId);
}

[[nodiscard]] wil::com_ptr<IFileSystem> GetLocalFileSystem() noexcept
{
    return GetSelfTestFileSystem(kBuiltinLocalFileSystemId);
}

class ShortReadFileReader final : public IFileReader
{
public:
    ShortReadFileReader(wil::com_ptr<IFileReader> inner,
                        unsigned long maxBytesPerRead,
                        DWORD delayMs,
                        bool failGetSize,
                        std::shared_ptr<std::atomic<uint32_t>> readCount) noexcept
        : _inner(std::move(inner)),
          _maxBytesPerRead(std::max<unsigned long>(maxBytesPerRead, 1u)),
          _delayMs(delayMs),
          _failGetSize(failGetSize),
          _readCount(std::move(readCount))
    {
    }

    ShortReadFileReader(const ShortReadFileReader&)            = delete;
    ShortReadFileReader(ShortReadFileReader&&)                 = delete;
    ShortReadFileReader& operator=(const ShortReadFileReader&) = delete;
    ShortReadFileReader& operator=(ShortReadFileReader&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileReader))
        {
            *ppvObject = static_cast<IFileReader*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    HRESULT STDMETHODCALLTYPE GetSize(uint64_t* sizeBytes) noexcept override
    {
        if (_failGetSize)
        {
            if (sizeBytes)
            {
                *sizeBytes = 0;
            }
            return E_FAIL;
        }
        if (! _inner)
        {
            return E_FAIL;
        }
        return _inner->GetSize(sizeBytes);
    }

    HRESULT STDMETHODCALLTYPE Seek(__int64 offset, unsigned long origin, uint64_t* newPosition) noexcept override
    {
        if (! _inner)
        {
            return E_FAIL;
        }
        return _inner->Seek(offset, origin, newPosition);
    }

    HRESULT STDMETHODCALLTYPE Read(void* buffer, unsigned long bytesToRead, unsigned long* bytesRead) noexcept override
    {
        if (bytesRead == nullptr)
        {
            return E_POINTER;
        }

        *bytesRead = 0;

        if (bytesToRead == 0)
        {
            return S_OK;
        }

        if (buffer == nullptr)
        {
            return E_POINTER;
        }

        if (! _inner)
        {
            return E_FAIL;
        }

        const unsigned long capped = std::min(bytesToRead, _maxBytesPerRead);
        if (_delayMs != 0)
        {
            ::Sleep(_delayMs);
        }
        if (_readCount)
        {
            _readCount->fetch_add(1u, std::memory_order_relaxed);
        }
        return _inner->Read(buffer, capped, bytesRead);
    }

private:
    ~ShortReadFileReader() = default;

    std::atomic_ulong _refCount{1};
    wil::com_ptr<IFileReader> _inner;
    unsigned long _maxBytesPerRead = 1;
    DWORD _delayMs                 = 0;
    bool _failGetSize              = false;
    std::shared_ptr<std::atomic<uint32_t>> _readCount;
};

// ShortReadFileSystem wraps a real IFileSystem/IFileSystemIO and limits every Read()
// call to at most maxBytesPerRead bytes.  Used as a regression guard to verify that
// the content-comparison engine handles partial reads correctly (i.e. it never assumes
// a single Read() returns the full file).
class ShortReadFileSystem final : public IFileSystem, public IFileSystemIO
{
public:
    ShortReadFileSystem(wil::com_ptr<IFileSystem> base,
                        std::filesystem::path shortReadRoot,
                        unsigned long maxBytesPerRead,
                        DWORD delayMs,
                        bool failGetSize,
                        std::shared_ptr<std::atomic<uint32_t>> readCount) noexcept
        : _base(std::move(base)),
          _shortReadRoot(std::move(shortReadRoot)),
          _maxBytesPerRead(std::max<unsigned long>(maxBytesPerRead, 1u)),
          _delayMs(delayMs),
          _failGetSize(failGetSize),
          _readCount(std::move(readCount))
    {
        if (_base)
        {
            static_cast<void>(_base->QueryInterface(__uuidof(IFileSystemIO), _baseIo.put_void()));
        }
    }

    ShortReadFileSystem(const ShortReadFileSystem&)            = delete;
    ShortReadFileSystem(ShortReadFileSystem&&)                 = delete;
    ShortReadFileSystem& operator=(const ShortReadFileSystem&) = delete;
    ShortReadFileSystem& operator=(ShortReadFileSystem&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
        {
            *ppvObject = static_cast<IFileSystem*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileSystemPathCapabilities2))
        {
            *ppvObject = static_cast<IFileSystemPathCapabilities2*>(this);
            AddRef();
            return S_OK;
        }

        if (riid == __uuidof(IFileSystemIO))
        {
            *ppvObject = static_cast<IFileSystemIO*>(this);
            AddRef();
            return S_OK;
        }

        if (_base)
        {
            return _base->QueryInterface(riid, ppvObject);
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    HRESULT STDMETHODCALLTYPE ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->ReadDirectoryInfo(path, ppFilesInformation);
    }

    HRESULT STDMETHODCALLTYPE CopyItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->CopyItem(sourcePath, destinationPath, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE MoveItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->MoveItem(sourcePath, destinationPath, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE
    DeleteItem(const wchar_t* path, FileSystemFlags flags, const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->DeleteItem(path, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE RenameItem(const wchar_t* sourcePath,
                                         const wchar_t* destinationPath,
                                         FileSystemFlags flags,
                                         const FileSystemOptions* options,
                                         IFileSystemCallback* callback,
                                         void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->RenameItem(sourcePath, destinationPath, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE CopyItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->CopyItems(sourcePaths, count, destinationFolder, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE MoveItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->MoveItems(sourcePaths, count, destinationFolder, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE DeleteItems(const wchar_t* const* paths,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->DeleteItems(paths, count, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE RenameItems(const FileSystemRenamePair* items,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->RenameItems(items, count, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->GetPathCapabilities(path, operation, jsonUtf8);
    }

    HRESULT STDMETHODCALLTYPE GetTransferHints(const wchar_t* path,
                                               FileSystemOperation operationType,
                                               FileSystemTransferEndpoint endpoint,
                                               FileSystemTransferHints* hints) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->GetTransferHints(path, operationType, endpoint, hints);
    }

    HRESULT STDMETHODCALLTYPE GetStorageCharacteristics(const wchar_t* path, FileSystemStorageCharacteristics* characteristics) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->GetStorageCharacteristics(path, characteristics);
    }

    HRESULT STDMETHODCALLTYPE GetAttributes(const wchar_t* path, unsigned long* fileAttributes) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->GetAttributes(path, fileAttributes);
    }

    HRESULT STDMETHODCALLTYPE CreateFileReader(const wchar_t* path, IFileReader** reader) noexcept override
    {
        if (reader == nullptr)
        {
            return E_POINTER;
        }
        *reader = nullptr;

        if (! _baseIo)
        {
            return E_POINTER;
        }

        wil::com_ptr<IFileReader> inner;
        const HRESULT hr = _baseIo->CreateFileReader(path, inner.put());
        if (FAILED(hr) || ! inner)
        {
            return FAILED(hr) ? hr : E_FAIL;
        }

        const std::wstring_view pathText(path ? path : L"");
        const std::wstring rootText = _shortReadRoot.wstring();
        const bool shouldShortRead  = ! rootText.empty() && OrdinalString::StartsWithNoCase(pathText, rootText);
        if (! shouldShortRead)
        {
            *reader = inner.detach();
            return S_OK;
        }

        auto* wrapper = new (std::nothrow) ShortReadFileReader(std::move(inner), _maxBytesPerRead, _delayMs, _failGetSize, _readCount);
        if (! wrapper)
        {
            return E_OUTOFMEMORY;
        }

        *reader = wrapper;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE CreateFileWriter(const wchar_t* path, FileSystemFlags flags, IFileWriter** writer) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->CreateFileWriter(path, flags, writer);
    }

    HRESULT STDMETHODCALLTYPE GetFileBasicInformation(const wchar_t* path, FileSystemBasicInformation* info) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->GetFileBasicInformation(path, info);
    }

    HRESULT STDMETHODCALLTYPE SetFileBasicInformation(const wchar_t* path, const FileSystemBasicInformation* info) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->SetFileBasicInformation(path, info);
    }

    HRESULT STDMETHODCALLTYPE GetItemProperties(const wchar_t* path, const char** jsonUtf8) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->GetItemProperties(path, jsonUtf8);
    }

private:
    ~ShortReadFileSystem() = default;

    std::atomic_ulong _refCount{1};
    wil::com_ptr<IFileSystem> _base;
    wil::com_ptr<IFileSystemIO> _baseIo;
    std::filesystem::path _shortReadRoot;
    unsigned long _maxBytesPerRead = 1;
    DWORD _delayMs                 = 0;
    bool _failGetSize              = false;
    std::shared_ptr<std::atomic<uint32_t>> _readCount;
};

[[nodiscard]] wil::com_ptr<IFileSystem> CreateShortReadFileSystem(const wil::com_ptr<IFileSystem>& base,
                                                                  const std::filesystem::path& shortReadRoot,
                                                                  unsigned long maxBytesPerRead,
                                                                  DWORD delayMs,
                                                                  bool failGetSize                                 = false,
                                                                  std::shared_ptr<std::atomic<uint32_t>> readCount = {}) noexcept
{
    wil::com_ptr<IFileSystem> wrapped;
    auto* wrapper = new (std::nothrow) ShortReadFileSystem(base, shortReadRoot, maxBytesPerRead, delayMs, failGetSize, std::move(readCount));
    if (! wrapper)
    {
        return {};
    }
    wrapped.attach(wrapper);
    return wrapped;
}

struct RawDirectoryEntrySpec final
{
    std::wstring name;
    unsigned long fileAttributes = FILE_ATTRIBUTE_ARCHIVE;
    bool malformedFileNameSize   = false;
};

struct ReadDirectoryTestBehavior
{
    std::filesystem::path targetPath;
    DWORD delayMs           = 0;
    bool returnMalformed    = false;
    unsigned long fakeCount = 1;
    HRESULT forcedHr        = S_OK;
    std::vector<RawDirectoryEntrySpec> rawEntries;
    std::shared_ptr<std::atomic<HRESULT>> forcedHrOverride;
    std::shared_ptr<std::atomic<uint32_t>> callCount;
    std::shared_ptr<std::atomic<uint32_t>> delayEnteredCount;
};

[[nodiscard]] std::wstring NormalizePathForNoCaseCompare(std::filesystem::path value) noexcept
{
    value = value.lexically_normal();
    while (! value.empty() && ! value.has_filename() && value != value.root_path())
    {
        value = value.parent_path();
    }

    std::wstring text = value.wstring();
    std::replace(text.begin(), text.end(), L'/', L'\\');

    if (text.rfind(L"\\\\?\\UNC\\", 0) == 0)
    {
        text.erase(0, 8);
        text.insert(0, L"\\\\");
    }
    else if (text.rfind(L"\\\\?\\", 0) == 0)
    {
        text.erase(0, 4);
    }

    if (! text.empty())
    {
        ::CharLowerBuffW(text.data(), static_cast<DWORD>(text.size()));
    }

    return text;
}

class RawFilesInformation final : public IFilesInformation
{
public:
    RawFilesInformation(std::vector<unsigned char> buffer, unsigned long count) noexcept : _buffer(std::move(buffer)), _count(count)
    {
    }

    RawFilesInformation(const RawFilesInformation&)            = delete;
    RawFilesInformation(RawFilesInformation&&)                 = delete;
    RawFilesInformation& operator=(const RawFilesInformation&) = delete;
    RawFilesInformation& operator=(RawFilesInformation&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFilesInformation))
        {
            *ppvObject = static_cast<IFilesInformation*>(this);
            AddRef();
            return S_OK;
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    HRESULT STDMETHODCALLTYPE GetBuffer(FileInfo** ppFileInfo) noexcept override
    {
        if (ppFileInfo == nullptr)
        {
            return E_POINTER;
        }

        if (_buffer.empty())
        {
            *ppFileInfo = nullptr;
            return S_OK;
        }

        *ppFileInfo = reinterpret_cast<FileInfo*>(_buffer.data());
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetBufferSize(unsigned long* pSize) noexcept override
    {
        if (pSize == nullptr)
        {
            return E_POINTER;
        }

        *pSize = static_cast<unsigned long>(_buffer.size());
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetAllocatedSize(unsigned long* pSize) noexcept override
    {
        if (pSize == nullptr)
        {
            return E_POINTER;
        }

        *pSize = static_cast<unsigned long>(_buffer.capacity());
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE GetCount(unsigned long* pCount) noexcept override
    {
        if (pCount == nullptr)
        {
            return E_POINTER;
        }

        *pCount = _count;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE Get(unsigned long index, FileInfo** ppEntry) noexcept override
    {
        if (ppEntry == nullptr)
        {
            return E_POINTER;
        }

        *ppEntry = nullptr;
        if (index != 0 || _buffer.empty())
        {
            return HRESULT_FROM_WIN32(ERROR_INVALID_INDEX);
        }

        *ppEntry = reinterpret_cast<FileInfo*>(_buffer.data());
        return S_OK;
    }

private:
    ~RawFilesInformation() = default;

    std::atomic_ulong _refCount{1};
    std::vector<unsigned char> _buffer;
    unsigned long _count = 0;
};

[[nodiscard]] std::vector<unsigned char> BuildMalformedDirectoryBuffer(std::wstring_view name) noexcept
{
    const size_t nameBytes = name.size() * sizeof(wchar_t);
    const size_t totalSize = offsetof(FileInfo, FileName) + nameBytes;

    std::vector<unsigned char> buffer(totalSize);
    if (buffer.empty())
    {
        return buffer;
    }

    auto* entry            = reinterpret_cast<FileInfo*>(buffer.data());
    entry->NextEntryOffset = static_cast<unsigned long>(sizeof(FileInfo) + 16u); // Intentionally larger than the backing buffer.
    entry->FileIndex       = 1;
    entry->CreationTime    = 0;
    entry->LastAccessTime  = 0;
    entry->LastWriteTime   = 0;
    entry->ChangeTime      = 0;
    entry->EndOfFile       = 1;
    entry->AllocationSize  = 1;
    entry->FileAttributes  = FILE_ATTRIBUTE_ARCHIVE;
    entry->FileNameSize    = static_cast<unsigned long>(nameBytes);
    entry->EaSize          = 0;

    if (nameBytes != 0)
    {
        std::memcpy(entry->FileName, name.data(), nameBytes);
    }

    return buffer;
}

[[nodiscard]] size_t AlignRawFileInfoEntrySize(size_t value) noexcept
{
    constexpr size_t kAlignment = alignof(void*);
    const size_t remainder      = value % kAlignment;
    return remainder == 0u ? value : value + (kAlignment - remainder);
}

[[nodiscard]] std::vector<unsigned char> BuildRawDirectoryBuffer(std::span<const RawDirectoryEntrySpec> entries) noexcept
{
    std::vector<size_t> offsets;
    offsets.reserve(entries.size());

    size_t totalSize = 0u;
    for (const RawDirectoryEntrySpec& entry : entries)
    {
        offsets.push_back(totalSize);
        const size_t nameBytes = entry.name.size() * sizeof(wchar_t);
        totalSize += AlignRawFileInfoEntrySize(offsetof(FileInfo, FileName) + nameBytes);
    }

    std::vector<unsigned char> buffer(totalSize);
    if (buffer.empty())
    {
        return buffer;
    }

    for (size_t index = 0u; index < entries.size(); ++index)
    {
        const RawDirectoryEntrySpec& source = entries[index];
        const size_t offset                 = offsets[index];
        const size_t nextOffset             = (index + 1u < offsets.size()) ? (offsets[index + 1u] - offset) : 0u;
        const size_t nameBytes              = source.name.size() * sizeof(wchar_t);

        auto* entry            = reinterpret_cast<FileInfo*>(buffer.data() + offset);
        entry->NextEntryOffset = static_cast<unsigned long>(nextOffset);
        entry->FileIndex       = static_cast<unsigned long>(index + 1u);
        entry->CreationTime    = 0;
        entry->LastAccessTime  = 0;
        entry->LastWriteTime   = 0;
        entry->ChangeTime      = 0;
        entry->EndOfFile       = 1;
        entry->AllocationSize  = 1;
        entry->FileAttributes  = source.fileAttributes;
        entry->FileNameSize    = static_cast<unsigned long>(nameBytes + (source.malformedFileNameSize ? 1u : 0u));
        entry->EaSize          = 0;

        if (nameBytes != 0u)
        {
            std::memcpy(entry->FileName, source.name.data(), nameBytes);
        }
    }

    return buffer;
}

class ReadDirectoryBehaviorFileSystem final : public IFileSystem
{
public:
    ReadDirectoryBehaviorFileSystem(wil::com_ptr<IFileSystem> base, ReadDirectoryTestBehavior behavior) noexcept
        : _base(std::move(base)),
          _behavior(std::move(behavior))
    {
        _normalizedTargetPath = NormalizePathForNoCaseCompare(_behavior.targetPath);
    }

    ReadDirectoryBehaviorFileSystem(const ReadDirectoryBehaviorFileSystem&)            = delete;
    ReadDirectoryBehaviorFileSystem(ReadDirectoryBehaviorFileSystem&&)                 = delete;
    ReadDirectoryBehaviorFileSystem& operator=(const ReadDirectoryBehaviorFileSystem&) = delete;
    ReadDirectoryBehaviorFileSystem& operator=(ReadDirectoryBehaviorFileSystem&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
        {
            *ppvObject = static_cast<IFileSystem*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileSystemPathCapabilities2))
        {
            *ppvObject = static_cast<IFileSystemPathCapabilities2*>(this);
            AddRef();
            return S_OK;
        }

        if (_base)
        {
            return _base->QueryInterface(riid, ppvObject);
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    HRESULT STDMETHODCALLTYPE ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept override
    {
        if (ppFilesInformation == nullptr)
        {
            return E_POINTER;
        }

        *ppFilesInformation = nullptr;
        if (! _base)
        {
            return E_POINTER;
        }

        const std::filesystem::path requestedPath(path ? path : L"");
        const std::wstring requested = NormalizePathForNoCaseCompare(requestedPath);
        const bool intercept         = _normalizedTargetPath.empty() || requested == _normalizedTargetPath;
        if (! intercept)
        {
            return _base->ReadDirectoryInfo(path, ppFilesInformation);
        }

        if (_behavior.callCount)
        {
            static_cast<void>(_behavior.callCount->fetch_add(1u, std::memory_order_acq_rel));
        }

        if (_behavior.delayMs != 0u)
        {
            if (_behavior.delayEnteredCount)
            {
                static_cast<void>(_behavior.delayEnteredCount->fetch_add(1u, std::memory_order_acq_rel));
            }
            ::Sleep(_behavior.delayMs);
        }

        const HRESULT forcedHr = _behavior.forcedHrOverride ? _behavior.forcedHrOverride->load(std::memory_order_acquire) : _behavior.forcedHr;
        if (FAILED(forcedHr))
        {
            return forcedHr;
        }

        if (! _behavior.rawEntries.empty())
        {
            auto* info =
                new (std::nothrow) RawFilesInformation(BuildRawDirectoryBuffer(_behavior.rawEntries), static_cast<unsigned long>(_behavior.rawEntries.size()));
            if (! info)
            {
                return E_OUTOFMEMORY;
            }

            *ppFilesInformation = info;
            return S_OK;
        }

        if (! _behavior.returnMalformed)
        {
            return _base->ReadDirectoryInfo(path, ppFilesInformation);
        }

        auto* info = new (std::nothrow) RawFilesInformation(BuildMalformedDirectoryBuffer(L"corrupt-entry.txt"), _behavior.fakeCount);
        if (! info)
        {
            return E_OUTOFMEMORY;
        }

        *ppFilesInformation = info;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE CopyItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->CopyItem(sourcePath, destinationPath, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE MoveItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->MoveItem(sourcePath, destinationPath, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE
    DeleteItem(const wchar_t* itemPath, FileSystemFlags flags, const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie) noexcept override
    {
        return _base ? _base->DeleteItem(itemPath, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE RenameItem(const wchar_t* sourcePath,
                                         const wchar_t* destinationPath,
                                         FileSystemFlags flags,
                                         const FileSystemOptions* options,
                                         IFileSystemCallback* callback,
                                         void* cookie) noexcept override
    {
        return _base ? _base->RenameItem(sourcePath, destinationPath, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE CopyItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        return _base ? _base->CopyItems(sourcePaths, count, destinationFolder, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE MoveItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        return _base ? _base->MoveItems(sourcePaths, count, destinationFolder, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE DeleteItems(const wchar_t* const* paths,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        return _base ? _base->DeleteItems(paths, count, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE RenameItems(const FileSystemRenamePair* items,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        return _base ? _base->RenameItems(items, count, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept override
    {
        return _base ? _base->GetPathCapabilities(path, operation, jsonUtf8) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetTransferHints(const wchar_t* path,
                                               FileSystemOperation operationType,
                                               FileSystemTransferEndpoint endpoint,
                                               FileSystemTransferHints* hints) noexcept override
    {
        return _base ? _base->GetTransferHints(path, operationType, endpoint, hints) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetStorageCharacteristics(const wchar_t* path, FileSystemStorageCharacteristics* characteristics) noexcept override
    {
        return _base ? _base->GetStorageCharacteristics(path, characteristics) : E_POINTER;
    }

private:
    ~ReadDirectoryBehaviorFileSystem() = default;

    std::atomic_ulong _refCount{1};
    wil::com_ptr<IFileSystem> _base;
    ReadDirectoryTestBehavior _behavior;
    std::wstring _normalizedTargetPath;
};

[[nodiscard]] wil::com_ptr<IFileSystem> CreateReadDirectoryBehaviorFileSystem(const wil::com_ptr<IFileSystem>& base,
                                                                              ReadDirectoryTestBehavior behavior) noexcept
{
    wil::com_ptr<IFileSystem> wrapped;
    auto* wrapper = new (std::nothrow) ReadDirectoryBehaviorFileSystem(base, std::move(behavior));
    if (! wrapper)
    {
        return {};
    }

    wrapped.attach(wrapper);
    return wrapped;
}

class PluginPathMappedRootFileSystem final : public IFileSystem, public IFileSystemIO
{
public:
    PluginPathMappedRootFileSystem(wil::com_ptr<IFileSystem> base, std::filesystem::path windowsRoot) noexcept
        : _base(std::move(base)),
          _windowsRoot(std::move(windowsRoot))
    {
        if (_base)
        {
            static_cast<void>(_base->QueryInterface(__uuidof(IFileSystemIO), _baseIo.put_void()));
        }
    }

    PluginPathMappedRootFileSystem(const PluginPathMappedRootFileSystem&)            = delete;
    PluginPathMappedRootFileSystem(PluginPathMappedRootFileSystem&&)                 = delete;
    PluginPathMappedRootFileSystem& operator=(const PluginPathMappedRootFileSystem&) = delete;
    PluginPathMappedRootFileSystem& operator=(PluginPathMappedRootFileSystem&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
        {
            *ppvObject = static_cast<IFileSystem*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileSystemPathCapabilities2))
        {
            *ppvObject = static_cast<IFileSystemPathCapabilities2*>(this);
            AddRef();
            return S_OK;
        }

        // Do not expose IInformations: DirectoryInfoCache uses it to decide path semantics and would
        // otherwise treat this wrapper as the file plugin, breaking plugin-path mapping.
        if (riid == __uuidof(IInformations))
        {
            *ppvObject = nullptr;
            return E_NOINTERFACE;
        }

        if (riid == __uuidof(IFileSystemIO))
        {
            if (! _baseIo)
            {
                *ppvObject = nullptr;
                return E_NOINTERFACE;
            }

            *ppvObject = static_cast<IFileSystemIO*>(this);
            AddRef();
            return S_OK;
        }

        if (_base)
        {
            return _base->QueryInterface(riid, ppvObject);
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    // IFileSystem
    HRESULT STDMETHODCALLTYPE ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->ReadDirectoryInfo(MapPath(path).c_str(), ppFilesInformation);
    }

    HRESULT STDMETHODCALLTYPE CopyItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->CopyItem(MapPath(sourcePath).c_str(), MapPath(destinationPath).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE MoveItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->MoveItem(MapPath(sourcePath).c_str(), MapPath(destinationPath).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE
    DeleteItem(const wchar_t* path, FileSystemFlags flags, const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie) noexcept override
    {
        return _base ? _base->DeleteItem(MapPath(path).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE RenameItem(const wchar_t* sourcePath,
                                         const wchar_t* destinationPath,
                                         FileSystemFlags flags,
                                         const FileSystemOptions* options,
                                         IFileSystemCallback* callback,
                                         void* cookie) noexcept override
    {
        return _base ? _base->RenameItem(MapPath(sourcePath).c_str(), MapPath(destinationPath).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE CopyItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mapped;
        std::vector<const wchar_t*> mappedPtrs;
        mapped.reserve(count);
        mappedPtrs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            mapped.emplace_back(MapPath(sourcePaths ? sourcePaths[i] : nullptr).wstring());
            mappedPtrs.emplace_back(mapped.back().c_str());
        }

        const std::filesystem::path mappedDestination = MapPath(destinationFolder);
        return _base->CopyItems(mappedPtrs.data(), count, mappedDestination.c_str(), flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE MoveItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mapped;
        std::vector<const wchar_t*> mappedPtrs;
        mapped.reserve(count);
        mappedPtrs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            mapped.emplace_back(MapPath(sourcePaths ? sourcePaths[i] : nullptr).wstring());
            mappedPtrs.emplace_back(mapped.back().c_str());
        }

        const std::filesystem::path mappedDestination = MapPath(destinationFolder);
        return _base->MoveItems(mappedPtrs.data(), count, mappedDestination.c_str(), flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE DeleteItems(const wchar_t* const* paths,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mapped;
        std::vector<const wchar_t*> mappedPtrs;
        mapped.reserve(count);
        mappedPtrs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            mapped.emplace_back(MapPath(paths ? paths[i] : nullptr).wstring());
            mappedPtrs.emplace_back(mapped.back().c_str());
        }

        return _base->DeleteItems(mappedPtrs.data(), count, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE RenameItems(const FileSystemRenamePair* items,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mappedSources;
        std::vector<FileSystemRenamePair> mappedPairs;
        mappedSources.reserve(count);
        mappedPairs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            const FileSystemRenamePair& src = items ? items[i] : FileSystemRenamePair{};
            mappedSources.emplace_back(MapPath(src.sourcePath).wstring());

            FileSystemRenamePair pair{};
            pair.sizeBytes  = sizeof(FileSystemRenamePair);
            pair.sourcePath = mappedSources.back().c_str();
            pair.newName    = src.newName;
            mappedPairs.emplace_back(pair);
        }

        return _base->RenameItems(mappedPairs.data(), count, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept override
    {
        return _base ? _base->GetPathCapabilities(path, operation, jsonUtf8) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetTransferHints(const wchar_t* path,
                                               FileSystemOperation operationType,
                                               FileSystemTransferEndpoint endpoint,
                                               FileSystemTransferHints* hints) noexcept override
    {
        return _base ? _base->GetTransferHints(MapPath(path).c_str(), operationType, endpoint, hints) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetStorageCharacteristics(const wchar_t* path, FileSystemStorageCharacteristics* characteristics) noexcept override
    {
        return _base ? _base->GetStorageCharacteristics(MapPath(path).c_str(), characteristics) : E_POINTER;
    }

    // IFileSystemIO
    HRESULT STDMETHODCALLTYPE GetAttributes(const wchar_t* path, unsigned long* fileAttributes) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->GetAttributes(MapPath(path).c_str(), fileAttributes);
    }

    HRESULT STDMETHODCALLTYPE CreateFileReader(const wchar_t* path, IFileReader** reader) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->CreateFileReader(MapPath(path).c_str(), reader);
    }

    HRESULT STDMETHODCALLTYPE CreateFileWriter(const wchar_t* path, FileSystemFlags flags, IFileWriter** writer) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->CreateFileWriter(MapPath(path).c_str(), flags, writer);
    }

    HRESULT STDMETHODCALLTYPE GetFileBasicInformation(const wchar_t* path, FileSystemBasicInformation* info) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->GetFileBasicInformation(MapPath(path).c_str(), info);
    }

    HRESULT STDMETHODCALLTYPE SetFileBasicInformation(const wchar_t* path, const FileSystemBasicInformation* info) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->SetFileBasicInformation(MapPath(path).c_str(), info);
    }

    HRESULT STDMETHODCALLTYPE GetItemProperties(const wchar_t* path, const char** jsonUtf8) noexcept override
    {
        if (! _baseIo)
        {
            return E_POINTER;
        }
        return _baseIo->GetItemProperties(MapPath(path).c_str(), jsonUtf8);
    }

private:
    ~PluginPathMappedRootFileSystem() = default;

    [[nodiscard]] std::filesystem::path MapPath(const wchar_t* path) const noexcept
    {
        if (! path || path[0] == L'\0')
        {
            return _windowsRoot;
        }

        std::wstring text(path);
        std::replace(text.begin(), text.end(), L'\\', L'/');

        const size_t start = text.find_first_not_of(L"/");
        if (start == std::wstring::npos)
        {
            return _windowsRoot;
        }
        text.erase(0, start);
        if (text.empty())
        {
            return _windowsRoot;
        }

        std::replace(text.begin(), text.end(), L'/', L'\\');
        return (_windowsRoot / std::filesystem::path(text)).lexically_normal();
    }

    std::atomic_ulong _refCount{1};
    wil::com_ptr<IFileSystem> _base;
    wil::com_ptr<IFileSystemIO> _baseIo;
    std::filesystem::path _windowsRoot;
};

class PluginPathMappedRootFileSystemNoIO final : public IFileSystem
{
public:
    PluginPathMappedRootFileSystemNoIO(wil::com_ptr<IFileSystem> base, std::filesystem::path windowsRoot) noexcept
        : _base(std::move(base)),
          _windowsRoot(std::move(windowsRoot))
    {
    }

    PluginPathMappedRootFileSystemNoIO(const PluginPathMappedRootFileSystemNoIO&)            = delete;
    PluginPathMappedRootFileSystemNoIO(PluginPathMappedRootFileSystemNoIO&&)                 = delete;
    PluginPathMappedRootFileSystemNoIO& operator=(const PluginPathMappedRootFileSystemNoIO&) = delete;
    PluginPathMappedRootFileSystemNoIO& operator=(PluginPathMappedRootFileSystemNoIO&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
        {
            *ppvObject = static_cast<IFileSystem*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileSystemPathCapabilities2))
        {
            *ppvObject = static_cast<IFileSystemPathCapabilities2*>(this);
            AddRef();
            return S_OK;
        }

        // Do not expose IInformations: DirectoryInfoCache uses it to decide path semantics and would
        // otherwise treat this wrapper as the file plugin, breaking plugin-path mapping.
        if (riid == __uuidof(IInformations))
        {
            *ppvObject = nullptr;
            return E_NOINTERFACE;
        }

        if (riid == __uuidof(IFileSystemIO))
        {
            *ppvObject = nullptr;
            return E_NOINTERFACE;
        }

        if (_base)
        {
            return _base->QueryInterface(riid, ppvObject);
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    // IFileSystem
    HRESULT STDMETHODCALLTYPE ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }
        return _base->ReadDirectoryInfo(MapPath(path).c_str(), ppFilesInformation);
    }

    HRESULT STDMETHODCALLTYPE CopyItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->CopyItem(MapPath(sourcePath).c_str(), MapPath(destinationPath).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE MoveItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->MoveItem(MapPath(sourcePath).c_str(), MapPath(destinationPath).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE
    DeleteItem(const wchar_t* path, FileSystemFlags flags, const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie) noexcept override
    {
        return _base ? _base->DeleteItem(MapPath(path).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE RenameItem(const wchar_t* sourcePath,
                                         const wchar_t* destinationPath,
                                         FileSystemFlags flags,
                                         const FileSystemOptions* options,
                                         IFileSystemCallback* callback,
                                         void* cookie) noexcept override
    {
        return _base ? _base->RenameItem(MapPath(sourcePath).c_str(), MapPath(destinationPath).c_str(), flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE CopyItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mapped;
        std::vector<const wchar_t*> mappedPtrs;
        mapped.reserve(count);
        mappedPtrs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            mapped.emplace_back(MapPath(sourcePaths ? sourcePaths[i] : nullptr).wstring());
            mappedPtrs.emplace_back(mapped.back().c_str());
        }

        const std::filesystem::path mappedDestination = MapPath(destinationFolder);
        return _base->CopyItems(mappedPtrs.data(), count, mappedDestination.c_str(), flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE MoveItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mapped;
        std::vector<const wchar_t*> mappedPtrs;
        mapped.reserve(count);
        mappedPtrs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            mapped.emplace_back(MapPath(sourcePaths ? sourcePaths[i] : nullptr).wstring());
            mappedPtrs.emplace_back(mapped.back().c_str());
        }

        const std::filesystem::path mappedDestination = MapPath(destinationFolder);
        return _base->MoveItems(mappedPtrs.data(), count, mappedDestination.c_str(), flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE DeleteItems(const wchar_t* const* paths,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mapped;
        std::vector<const wchar_t*> mappedPtrs;
        mapped.reserve(count);
        mappedPtrs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            mapped.emplace_back(MapPath(paths ? paths[i] : nullptr).wstring());
            mappedPtrs.emplace_back(mapped.back().c_str());
        }

        return _base->DeleteItems(mappedPtrs.data(), count, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE RenameItems(const FileSystemRenamePair* items,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        std::vector<std::wstring> mappedSources;
        std::vector<FileSystemRenamePair> mappedPairs;
        mappedSources.reserve(count);
        mappedPairs.reserve(count);

        for (unsigned long i = 0; i < count; ++i)
        {
            const FileSystemRenamePair& src = items ? items[i] : FileSystemRenamePair{};
            mappedSources.emplace_back(MapPath(src.sourcePath).wstring());

            FileSystemRenamePair pair{};
            pair.sizeBytes  = sizeof(FileSystemRenamePair);
            pair.sourcePath = mappedSources.back().c_str();
            pair.newName    = src.newName;
            mappedPairs.emplace_back(pair);
        }

        return _base->RenameItems(mappedPairs.data(), count, flags, options, callback, cookie);
    }

    HRESULT STDMETHODCALLTYPE GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept override
    {
        return _base ? _base->GetPathCapabilities(path, operation, jsonUtf8) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetTransferHints(const wchar_t* path,
                                               FileSystemOperation operationType,
                                               FileSystemTransferEndpoint endpoint,
                                               FileSystemTransferHints* hints) noexcept override
    {
        return _base ? _base->GetTransferHints(MapPath(path).c_str(), operationType, endpoint, hints) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetStorageCharacteristics(const wchar_t* path, FileSystemStorageCharacteristics* characteristics) noexcept override
    {
        return _base ? _base->GetStorageCharacteristics(MapPath(path).c_str(), characteristics) : E_POINTER;
    }

private:
    ~PluginPathMappedRootFileSystemNoIO() = default;

    [[nodiscard]] std::filesystem::path MapPath(const wchar_t* path) const noexcept
    {
        if (! path || path[0] == L'\0')
        {
            return _windowsRoot;
        }

        std::wstring text(path);
        std::replace(text.begin(), text.end(), L'\\', L'/');

        const size_t start = text.find_first_not_of(L"/");
        if (start == std::wstring::npos)
        {
            return _windowsRoot;
        }
        text.erase(0, start);
        if (text.empty())
        {
            return _windowsRoot;
        }

        std::replace(text.begin(), text.end(), L'/', L'\\');
        return (_windowsRoot / std::filesystem::path(text)).lexically_normal();
    }

    std::atomic_ulong _refCount{1};
    wil::com_ptr<IFileSystem> _base;
    std::filesystem::path _windowsRoot;
};

class CountingReadDirectoryFileSystem final : public IFileSystem
{
public:
    CountingReadDirectoryFileSystem(wil::com_ptr<IFileSystem> base, std::atomic_uint32_t* counter) noexcept : _base(std::move(base)), _counter(counter)
    {
    }

    CountingReadDirectoryFileSystem(const CountingReadDirectoryFileSystem&)            = delete;
    CountingReadDirectoryFileSystem(CountingReadDirectoryFileSystem&&)                 = delete;
    CountingReadDirectoryFileSystem& operator=(const CountingReadDirectoryFileSystem&) = delete;
    CountingReadDirectoryFileSystem& operator=(CountingReadDirectoryFileSystem&&)      = delete;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) noexcept override
    {
        if (ppvObject == nullptr)
        {
            return E_POINTER;
        }

        if (riid == __uuidof(IUnknown) || riid == __uuidof(IFileSystem))
        {
            *ppvObject = static_cast<IFileSystem*>(this);
            AddRef();
            return S_OK;
        }
        if (riid == __uuidof(IFileSystemPathCapabilities2))
        {
            *ppvObject = static_cast<IFileSystemPathCapabilities2*>(this);
            AddRef();
            return S_OK;
        }

        if (_base)
        {
            return _base->QueryInterface(riid, ppvObject);
        }

        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() noexcept override
    {
        return _refCount.fetch_add(1, std::memory_order_relaxed) + 1;
    }

    ULONG STDMETHODCALLTYPE Release() noexcept override
    {
        const ULONG current = _refCount.fetch_sub(1, std::memory_order_acq_rel) - 1;
        if (current == 0)
        {
            delete this;
        }
        return current;
    }

    // IFileSystem
    HRESULT STDMETHODCALLTYPE ReadDirectoryInfo(const wchar_t* path, IFilesInformation** ppFilesInformation) noexcept override
    {
        if (! _base)
        {
            return E_POINTER;
        }

        if (_counter)
        {
            static_cast<void>(_counter->fetch_add(1u, std::memory_order_relaxed));
        }

        return _base->ReadDirectoryInfo(path, ppFilesInformation);
    }

    HRESULT STDMETHODCALLTYPE CopyItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->CopyItem(sourcePath, destinationPath, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE MoveItem(const wchar_t* sourcePath,
                                       const wchar_t* destinationPath,
                                       FileSystemFlags flags,
                                       const FileSystemOptions* options,
                                       IFileSystemCallback* callback,
                                       void* cookie) noexcept override
    {
        return _base ? _base->MoveItem(sourcePath, destinationPath, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE
    DeleteItem(const wchar_t* path, FileSystemFlags flags, const FileSystemOptions* options, IFileSystemCallback* callback, void* cookie) noexcept override
    {
        return _base ? _base->DeleteItem(path, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE RenameItem(const wchar_t* sourcePath,
                                         const wchar_t* destinationPath,
                                         FileSystemFlags flags,
                                         const FileSystemOptions* options,
                                         IFileSystemCallback* callback,
                                         void* cookie) noexcept override
    {
        return _base ? _base->RenameItem(sourcePath, destinationPath, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE CopyItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        return _base ? _base->CopyItems(sourcePaths, count, destinationFolder, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE MoveItems(const wchar_t* const* sourcePaths,
                                        unsigned long count,
                                        const wchar_t* destinationFolder,
                                        FileSystemFlags flags,
                                        const FileSystemOptions* options,
                                        IFileSystemCallback* callback,
                                        void* cookie) noexcept override
    {
        return _base ? _base->MoveItems(sourcePaths, count, destinationFolder, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE DeleteItems(const wchar_t* const* paths,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        return _base ? _base->DeleteItems(paths, count, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE RenameItems(const FileSystemRenamePair* items,
                                          unsigned long count,
                                          FileSystemFlags flags,
                                          const FileSystemOptions* options,
                                          IFileSystemCallback* callback,
                                          void* cookie) noexcept override
    {
        return _base ? _base->RenameItems(items, count, flags, options, callback, cookie) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetPathCapabilities(const wchar_t* path, FileSystemOperation operation, const char** jsonUtf8) noexcept override
    {
        return _base ? _base->GetPathCapabilities(path, operation, jsonUtf8) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetTransferHints(const wchar_t* path,
                                               FileSystemOperation operationType,
                                               FileSystemTransferEndpoint endpoint,
                                               FileSystemTransferHints* hints) noexcept override
    {
        return _base ? _base->GetTransferHints(path, operationType, endpoint, hints) : E_POINTER;
    }

    HRESULT STDMETHODCALLTYPE GetStorageCharacteristics(const wchar_t* path, FileSystemStorageCharacteristics* characteristics) noexcept override
    {
        return _base ? _base->GetStorageCharacteristics(path, characteristics) : E_POINTER;
    }

private:
    ~CountingReadDirectoryFileSystem() = default;

    std::atomic_ulong _refCount{1};
    wil::com_ptr<IFileSystem> _base;
    std::atomic_uint32_t* _counter = nullptr;
};

[[nodiscard]] wil::com_ptr<IFileSystem> CreatePluginPathMappedRootFileSystem(const wil::com_ptr<IFileSystem>& base,
                                                                             const std::filesystem::path& windowsRoot) noexcept
{
    wil::com_ptr<IFileSystem> wrapped;
    auto* wrapper = new (std::nothrow) PluginPathMappedRootFileSystem(base, windowsRoot);
    if (! wrapper)
    {
        return {};
    }
    wrapped.attach(wrapper);
    return wrapped;
}

[[nodiscard]] wil::com_ptr<IFileSystem> CreatePluginPathMappedRootFileSystemNoIO(const wil::com_ptr<IFileSystem>& base,
                                                                                 const std::filesystem::path& windowsRoot) noexcept
{
    wil::com_ptr<IFileSystem> wrapped;
    auto* wrapper = new (std::nothrow) PluginPathMappedRootFileSystemNoIO(base, windowsRoot);
    if (! wrapper)
    {
        return {};
    }
    wrapped.attach(wrapper);
    return wrapped;
}

[[nodiscard]] wil::com_ptr<IFileSystem> CreateCountingReadDirectoryFileSystem(const wil::com_ptr<IFileSystem>& base, std::atomic_uint32_t* counter) noexcept
{
    wil::com_ptr<IFileSystem> wrapped;
    auto* wrapper = new (std::nothrow) CountingReadDirectoryFileSystem(base, counter);
    if (! wrapper)
    {
        return {};
    }
    wrapped.attach(wrapper);
    return wrapped;
}

[[nodiscard]] wil::com_ptr<IFileSystem> GetDummyFileSystem() noexcept
{
    return GetSelfTestFileSystem(kBuiltinDummyFileSystemId);
}

[[nodiscard]] bool CreateFileSystemIo(const wil::com_ptr<IFileSystem>& fs, wil::com_ptr<IFileSystemIO>& outIo) noexcept
{
    outIo.reset();
    if (! fs)
    {
        return false;
    }

    const HRESULT hr = fs->QueryInterface(__uuidof(IFileSystemIO), outIo.put_void());
    return SUCCEEDED(hr) && static_cast<bool>(outIo);
}

[[nodiscard]] bool CreateFileSystemSearch(const wil::com_ptr<IFileSystem>& fs, wil::com_ptr<IFileSystemSearch>& outSearch) noexcept
{
    outSearch.reset();
    if (! fs)
    {
        return false;
    }

    const HRESULT hr = fs->QueryInterface(__uuidof(IFileSystemSearch), outSearch.put_void());
    return SUCCEEDED(hr) && static_cast<bool>(outSearch);
}

[[nodiscard]] std::wstring CopySearchString(const wchar_t* text, unsigned long sizeBytes) noexcept
{
    if (text == nullptr)
    {
        return {};
    }

    if (sizeBytes != 0)
    {
        return std::wstring(text, sizeBytes / sizeof(wchar_t));
    }

    return std::wstring(text);
}

struct RecordedSearchMatch final
{
    std::wstring fullPath;
    std::wstring relativePath;
    std::wstring displayName;
    std::wstring previewText;
    int64_t creationTime     = 0;
    int64_t lastAccessTime   = 0;
    int64_t lastWriteTime    = 0;
    int64_t changeTime       = 0;
    int64_t endOfFile        = 0;
    int64_t allocationSize   = 0;
    uint32_t matchedBy       = 0;
    unsigned long attributes = 0;
};

struct RecordedSearchProgress final
{
    FileSystemSearchPhase phase                                 = FILESYSTEM_SEARCH_PHASE_INITIALIZING;
    FileSystemSearchBackend backend                             = FILESYSTEM_SEARCH_BACKEND_UNKNOWN;
    uint32_t warningFlags                                       = FILESYSTEM_SEARCH_WARNING_NONE;
    HRESULT statusHint                                          = S_OK;
    uint64_t scannedDirectories                                 = 0u;
    uint64_t scannedFiles                                       = 0u;
    uint64_t candidateFiles                                     = 0u;
    uint64_t matchedEntries                                     = 0u;
    LocalSearchIndexCore::StoreState storeState                 = LocalSearchIndexCore::StoreState::Unknown;
    LocalSearchIndexCore::SyncPhase syncPhase                   = LocalSearchIndexCore::SyncPhase::Idle;
    LocalSearchIndexCore::QueryExecutionMode queryExecutionMode = LocalSearchIndexCore::QueryExecutionMode::Unknown;
    LocalSearchIndexCore::FallbackReason fallbackReason         = LocalSearchIndexCore::FallbackReason::None;
    uint64_t completedRoots                                     = 0u;
    uint64_t totalRoots                                         = 0u;
    std::wstring activeRoot;
    std::wstring currentPath;
};

class BrokerProgressRecorder final
{
public:
    BrokerProgressRecorder()                                         = default;
    BrokerProgressRecorder(const BrokerProgressRecorder&)            = delete;
    BrokerProgressRecorder(BrokerProgressRecorder&&)                 = delete;
    BrokerProgressRecorder& operator=(const BrokerProgressRecorder&) = delete;
    BrokerProgressRecorder& operator=(BrokerProgressRecorder&&)      = delete;

    static HRESULT STDMETHODCALLTYPE ProgressThunk(const SearchServiceBroker::QueryProgress* progress, void* cookie) noexcept
    {
        if (progress == nullptr || cookie == nullptr)
        {
            return E_POINTER;
        }

        auto& recorder = *static_cast<BrokerProgressRecorder*>(cookie);
        RecordedSearchProgress copy{};
        copy.phase              = progress->phase;
        copy.backend            = FILESYSTEM_SEARCH_BACKEND_SERVICE;
        copy.warningFlags       = progress->warningFlags;
        copy.statusHint         = progress->statusHint;
        copy.scannedDirectories = progress->scannedDirectories;
        copy.scannedFiles       = progress->scannedFiles;
        copy.candidateFiles     = progress->candidateFiles;
        copy.matchedEntries     = progress->matchedEntries;
        copy.storeState         = progress->storeState;
        copy.syncPhase          = progress->syncPhase;
        copy.queryExecutionMode = progress->queryExecutionMode;
        copy.fallbackReason     = progress->fallbackReason;
        copy.completedRoots     = progress->completedRoots;
        copy.totalRoots         = progress->totalRoots;
        copy.activeRoot         = progress->activeRoot;
        copy.currentPath        = progress->currentPath;

        std::lock_guard lock(recorder._mutex);
        recorder._snapshots.push_back(std::move(copy));
        return S_OK;
    }

    [[nodiscard]] std::vector<RecordedSearchProgress> Snapshots() const noexcept
    {
        std::lock_guard lock(_mutex);
        return _snapshots;
    }

private:
    mutable std::mutex _mutex;
    std::vector<RecordedSearchProgress> _snapshots;
};

class BrokerBatchRecorder final
{
public:
    BrokerBatchRecorder() noexcept : _startedAt(std::chrono::steady_clock::now())
    {
    }

    BrokerBatchRecorder(const BrokerBatchRecorder&)            = delete;
    BrokerBatchRecorder(BrokerBatchRecorder&&)                 = delete;
    BrokerBatchRecorder& operator=(const BrokerBatchRecorder&) = delete;
    BrokerBatchRecorder& operator=(BrokerBatchRecorder&&)      = delete;

    static HRESULT STDMETHODCALLTYPE CandidateBatchThunk(LocalSearchIndexCore::Candidate* candidates,
                                                         size_t count,
                                                         size_t* consumedCount,
                                                         void* cookie) noexcept
    {
        if (consumedCount == nullptr || cookie == nullptr)
        {
            return E_POINTER;
        }

        if (count != 0u && candidates == nullptr)
        {
            return E_POINTER;
        }

        auto& recorder = *static_cast<BrokerBatchRecorder*>(cookie);

        std::lock_guard lock(recorder._mutex);
        if (! recorder._firstBatchElapsedMs.has_value())
        {
            const auto elapsed = std::chrono::duration_cast<std::chrono::milliseconds>(std::chrono::steady_clock::now() - recorder._startedAt).count();
            recorder._firstBatchElapsedMs =
                elapsed <= 0 ? 0u
                             : (elapsed >= static_cast<decltype(elapsed)>(std::numeric_limits<uint32_t>::max()) ? std::numeric_limits<uint32_t>::max()
                                                                                                                : static_cast<uint32_t>(elapsed));
        }

        recorder._batchesSeen += 1u;
        for (size_t index = 0; index < count; ++index)
        {
            recorder._candidates.push_back(candidates[index]);
        }

        *consumedCount = count;
        return S_OK;
    }

    [[nodiscard]] std::optional<uint32_t> FirstBatchElapsedMs() const noexcept
    {
        std::lock_guard lock(_mutex);
        return _firstBatchElapsedMs;
    }

    [[nodiscard]] uint32_t BatchesSeen() const noexcept
    {
        std::lock_guard lock(_mutex);
        return _batchesSeen;
    }

    [[nodiscard]] std::vector<LocalSearchIndexCore::Candidate> Candidates() const noexcept
    {
        std::lock_guard lock(_mutex);
        return _candidates;
    }

private:
    const std::chrono::steady_clock::time_point _startedAt;
    mutable std::mutex _mutex;
    std::optional<uint32_t> _firstBatchElapsedMs;
    uint32_t _batchesSeen = 0u;
    std::vector<LocalSearchIndexCore::Candidate> _candidates;
};

class RecordingSearchCallback final : public IFileSystemSearchCallback
{
public:
    enum class Mode : uint8_t
    {
        Success,
        Cancel,
        FailProgress,
        FailCancel,
        AbortProgress,
        AbortMatch,
        FailMatch,
        CancelAfterMatch,
    };

    explicit RecordingSearchCallback(Mode mode = Mode::Success, uint32_t cancelAfterChecks = 0u) noexcept : _mode(mode), _cancelAfterChecks(cancelAfterChecks)
    {
    }

    RecordingSearchCallback(const RecordingSearchCallback&)            = delete;
    RecordingSearchCallback(RecordingSearchCallback&&)                 = delete;
    RecordingSearchCallback& operator=(const RecordingSearchCallback&) = delete;
    RecordingSearchCallback& operator=(RecordingSearchCallback&&)      = delete;

    HRESULT STDMETHODCALLTYPE FileSystemSearchMatch(const ::FileSystemSearchMatch* searchMatch, [[maybe_unused]] void* cookie) noexcept override
    {
        if (searchMatch == nullptr)
        {
            return E_POINTER;
        }

        if (searchMatch->sizeBytes != sizeof(::FileSystemSearchMatch))
        {
            return E_INVALIDARG;
        }

        _matchCalls.fetch_add(1u, std::memory_order_relaxed);

        if (_mode == Mode::AbortMatch)
        {
            return E_ABORT;
        }

        if (_mode == Mode::FailMatch)
        {
            return E_ACCESSDENIED;
        }

        RecordedSearchMatch copy{};
        copy.fullPath       = CopySearchString(searchMatch->fullPath, searchMatch->fullPathSize);
        copy.relativePath   = CopySearchString(searchMatch->relativePath, searchMatch->relativePathSize);
        copy.displayName    = CopySearchString(searchMatch->displayName, searchMatch->displayNameSize);
        copy.previewText    = CopySearchString(searchMatch->previewText, searchMatch->previewTextSize);
        copy.creationTime   = searchMatch->creationTime;
        copy.lastAccessTime = searchMatch->lastAccessTime;
        copy.lastWriteTime  = searchMatch->lastWriteTime;
        copy.changeTime     = searchMatch->changeTime;
        copy.endOfFile      = searchMatch->endOfFile;
        copy.allocationSize = searchMatch->allocationSize;
        copy.matchedBy      = searchMatch->matchedBy;
        copy.attributes     = searchMatch->fileAttributes;

        std::lock_guard lock(_mutex);
        _matches.push_back(std::move(copy));
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemSearchProgress(const ::FileSystemSearchProgress* searchProgress, [[maybe_unused]] void* cookie) noexcept override
    {
        if (searchProgress == nullptr)
        {
            return E_POINTER;
        }

        if (searchProgress->sizeBytes != sizeof(::FileSystemSearchProgress))
        {
            return E_INVALIDARG;
        }

        _progressCalls.fetch_add(1u, std::memory_order_relaxed);
        if (searchProgress->currentPath == nullptr)
        {
            _nullPathProgressCalls.fetch_add(1u, std::memory_order_relaxed);
        }

        RecordedSearchProgress copy{};
        copy.phase              = searchProgress->phase;
        copy.backend            = searchProgress->backend;
        copy.warningFlags       = searchProgress->warningFlags;
        copy.statusHint         = searchProgress->statusHint;
        copy.scannedDirectories = searchProgress->scannedDirectories;
        copy.scannedFiles       = searchProgress->scannedFiles;
        copy.candidateFiles     = searchProgress->candidateFiles;
        copy.matchedEntries     = searchProgress->matchedEntries;
        copy.currentPath        = CopySearchString(searchProgress->currentPath, searchProgress->currentPathSize);
        {
            std::lock_guard lock(_mutex);
            _progress.push_back(std::move(copy));
        }

        if (_mode == Mode::FailProgress)
        {
            return HRESULT_FROM_WIN32(ERROR_RETRY);
        }

        if (_mode == Mode::AbortProgress)
        {
            return E_ABORT;
        }

        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemSearchShouldCancel(BOOL* pCancel, [[maybe_unused]] void* cookie) noexcept override
    {
        if (pCancel == nullptr)
        {
            return E_POINTER;
        }

        _cancelCalls.fetch_add(1u, std::memory_order_relaxed);

        if (_mode == Mode::FailCancel)
        {
            return E_ACCESSDENIED;
        }

        const uint32_t cancelCalls = _cancelCalls.load(std::memory_order_acquire);
        *pCancel                   = (_mode == Mode::Cancel || (_mode == Mode::CancelAfterMatch && _matchCalls.load(std::memory_order_acquire) != 0u) ||
                                      (_cancelAfterChecks != 0u && cancelCalls >= _cancelAfterChecks))
                                         ? TRUE
                                         : FALSE;
        return S_OK;
    }

    [[nodiscard]] std::vector<RecordedSearchMatch> Matches() const noexcept
    {
        std::lock_guard lock(_mutex);
        return _matches;
    }

    [[nodiscard]] uint32_t ProgressCalls() const noexcept
    {
        return _progressCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint32_t MatchCalls() const noexcept
    {
        return _matchCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint32_t CancelCalls() const noexcept
    {
        return _cancelCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint32_t NullPathProgressCalls() const noexcept
    {
        return _nullPathProgressCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] std::vector<RecordedSearchProgress> ProgressSnapshots() const noexcept
    {
        std::lock_guard lock(_mutex);
        return _progress;
    }

private:
    Mode _mode                  = Mode::Success;
    uint32_t _cancelAfterChecks = 0u;
    mutable std::mutex _mutex;
    std::vector<RecordedSearchMatch> _matches;
    std::vector<RecordedSearchProgress> _progress;
    std::atomic<uint32_t> _matchCalls{0};
    std::atomic<uint32_t> _progressCalls{0};
    std::atomic<uint32_t> _cancelCalls{0};
    std::atomic<uint32_t> _nullPathProgressCalls{0};
};

[[nodiscard]] const RecordedSearchMatch* FindRecordedSearchMatch(const std::vector<RecordedSearchMatch>& matches, std::wstring_view displayName) noexcept
{
    const auto it = std::find_if(
        matches.begin(), matches.end(), [&](const RecordedSearchMatch& match) noexcept { return std::wstring_view(match.displayName) == displayName; });
    return it != matches.end() ? &*it : nullptr;
}

[[nodiscard]] const RecordedSearchProgress* FindRecordedSearchProgress(const std::vector<RecordedSearchProgress>& progress,
                                                                       FileSystemSearchPhase phase) noexcept
{
    const auto it = std::find_if(progress.begin(), progress.end(), [&](const RecordedSearchProgress& snapshot) noexcept { return snapshot.phase == phase; });
    return it != progress.end() ? &*it : nullptr;
}

[[nodiscard]] bool PrepareSearchCaseRoot(const std::filesystem::path& root, std::wstring_view name, std::filesystem::path& outPath) noexcept
{
    outPath = root / std::filesystem::path(name);
    std::error_code removeError;
    std::filesystem::remove_all(outPath, removeError);
    return SelfTest::EnsureDirectory(outPath);
}

[[nodiscard]] std::filesystem::path GetSiblingExecutablePath(std::wstring_view fileName) noexcept
{
    std::filesystem::path path;
    wchar_t buffer[MAX_PATH] = {};
    const DWORD written      = ::GetModuleFileNameW(nullptr, buffer, static_cast<DWORD>(std::size(buffer)));
    if (written == 0u || written >= std::size(buffer))
    {
        return path;
    }

    path = std::filesystem::path(buffer).parent_path() / std::filesystem::path(fileName);
    return path;
}

[[nodiscard]] std::wstring MakeUniquePipeName() noexcept
{
    return std::format(LR"(\\.\pipe\RedSalamander.SearchService.Test.{})", MakeGuidText());
}

// Raw protocol fixtures intentionally use synchronous I/O, unlike the broker's
// cancellable overlapped client. Reuse this bounded connector when a fixture
// must occupy an instance without sending a complete service request.
[[nodiscard]] wil::unique_handle ConnectSearchServiceFixturePipe(std::wstring_view pipeName,
                                                                 uint32_t timeoutMs,
                                                                 DWORD& error,
                                                                 uint32_t* attempts = nullptr) noexcept
{
    if (attempts != nullptr)
        *attempts = 0u;
    const std::wstring name(pipeName);
    const ULONGLONG deadline = GetTickCount64() + SelfTest::ScaleTimeout(timeoutMs);
    for (;;)
    {
        if (attempts != nullptr)
            ++(*attempts);
        wil::unique_handle pipe(CreateFileW(name.c_str(), GENERIC_READ | GENERIC_WRITE, 0u, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
        if (pipe)
        {
            error = ERROR_SUCCESS;
            return pipe;
        }
        error               = GetLastError();
        const ULONGLONG now = GetTickCount64();
        if ((error != ERROR_FILE_NOT_FOUND && error != ERROR_PIPE_BUSY && error != ERROR_SEM_TIMEOUT) || now >= deadline)
            return {};

        // WaitNamedPipe returns immediately while no instance exists; success
        // also does not reserve that instance against another client.
        static_cast<void>(WaitNamedPipeW(name.c_str(), static_cast<DWORD>((std::min<ULONGLONG>)(50u, deadline - now))));
        const ULONGLONG afterWait = GetTickCount64();
        if (afterWait < deadline)
            Sleep(static_cast<DWORD>((std::min<ULONGLONG>)(10u, deadline - afterWait)));
    }
}

// Freshly linked service images and cold SQLite stores can legitimately spend
// several seconds in verification and initialization before creating the pipe.
constexpr uint32_t kForegroundSearchServiceReadinessTimeoutMs = 30'000u;

[[nodiscard]] bool WaitForSearchServiceStatus(SelfTest::CaseState& state,
                                              SearchServiceBroker::ServiceStatus& outStatus,
                                              std::wstring_view expectedPipeName,
                                              std::wstring_view context,
                                              uint32_t timeoutMs = kForegroundSearchServiceReadinessTimeoutMs) noexcept
{
    const auto deadline =
        std::chrono::steady_clock::now() + std::chrono::milliseconds{static_cast<std::chrono::milliseconds::rep>(SelfTest::ScaleTimeout(timeoutMs))};
    HRESULT lastHr = HRESULT_FROM_WIN32(ERROR_TIMEOUT);
    while (std::chrono::steady_clock::now() < deadline)
    {
        SearchServiceBroker::ServiceStatus candidate{};
        lastHr = SearchServiceBroker::GetStatus(candidate);
        if (SUCCEEDED(lastHr) && (expectedPipeName.empty() || EqualsIgnoreCase(candidate.pipeName, expectedPipeName)))
        {
            outStatus = std::move(candidate);
            return true;
        }

        std::this_thread::sleep_for(std::chrono::milliseconds{100});
    }

    state.Require(false,
                  std::format(L"Timed out waiting for SearchServiceBroker::GetStatus for {}. expectedPipe='{}' lastHr=0x{:08X}",
                              context,
                              expectedPipeName,
                              static_cast<unsigned long>(lastHr)));
    return false;
}

struct CapturedProcessResult final
{
    DWORD exitCode = 0u;
    std::string output;
};

[[nodiscard]] bool RunProcessAndCaptureOutput(std::wstring_view executablePath,
                                              const std::vector<std::wstring>& arguments,
                                              DWORD timeoutMs,
                                              CapturedProcessResult& outResult,
                                              std::wstring& outError) noexcept
{
    outResult = {};
    outError.clear();
    const RedSalamander::TestSupport::ChildProcessResult sharedResult = RedSalamander::TestSupport::RunChildProcess(
        {.executablePath = std::filesystem::path(executablePath), .arguments = arguments, .timeout = std::chrono::milliseconds(timeoutMs)});
    if (! sharedResult.Completed())
    {
        outError = sharedResult.diagnostic;
        return false;
    }

    outResult.exitCode = sharedResult.exitCode;
    try
    {
        outResult.output = sharedResult.stdoutBytes;
        outResult.output.append(sharedResult.stderrBytes);
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        // Mandatory: self-test helper runs under noexcept tests. Fail the adapter instead of unwinding.
        outError = L"Process output merge failed with std::exception.";
        return false;
    }
    return true;
}

[[nodiscard]] bool TryReadPortableExecutableSubsystem(std::wstring_view filePath, WORD& outSubsystem, std::wstring& outError) noexcept
{
    outSubsystem = 0u;
    outError.clear();
    const std::wstring pathText(filePath);

    wil::unique_handle file(::CreateFileW(
        pathText.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
    if (! file)
    {
        outError = std::format(L"CreateFileW failed for '{}'. error={}", pathText, GetLastError());
        return false;
    }

    LARGE_INTEGER size{};
    if (::GetFileSizeEx(file.get(), &size) == 0)
    {
        outError = std::format(L"GetFileSizeEx failed for '{}'. error={}", pathText, GetLastError());
        return false;
    }

    if (size.QuadPart < static_cast<LONGLONG>(sizeof(IMAGE_DOS_HEADER)))
    {
        outError = std::format(L"'{}' is too small to be a PE image.", pathText);
        return false;
    }

    if (size.QuadPart > static_cast<LONGLONG>(std::numeric_limits<DWORD>::max()))
    {
        outError = std::format(L"'{}' is too large for the PE self-test reader.", pathText);
        return false;
    }

    std::vector<std::byte> bytes;
    try
    {
        bytes.resize(static_cast<size_t>(size.QuadPart));
    }
    catch (const std::bad_alloc&)
    {
        std::terminate();
    }
    catch (const std::exception&)
    {
        // Mandatory: self-test helper runs under noexcept tests. Fail the helper instead of unwinding.
        outError = L"Allocating the PE image buffer failed with std::exception.";
        return false;
    }

    DWORD bytesRead = 0u;
    if (::ReadFile(file.get(), bytes.data(), static_cast<DWORD>(bytes.size()), &bytesRead, nullptr) == 0)
    {
        outError = std::format(L"ReadFile failed for '{}'. error={}", pathText, GetLastError());
        return false;
    }

    if (bytesRead != bytes.size())
    {
        outError = std::format(L"ReadFile returned {} bytes for '{}', expected {}.", bytesRead, pathText, bytes.size());
        return false;
    }

    const auto* dosHeader = reinterpret_cast<const IMAGE_DOS_HEADER*>(bytes.data());
    if (dosHeader->e_magic != IMAGE_DOS_SIGNATURE)
    {
        outError = std::format(L"'{}' is missing the DOS signature.", pathText);
        return false;
    }

    if (dosHeader->e_lfanew < 0)
    {
        outError = std::format(L"'{}' has a negative PE header offset.", pathText);
        return false;
    }

    const size_t ntHeaderOffset = static_cast<size_t>(dosHeader->e_lfanew);
    if (ntHeaderOffset + sizeof(DWORD) + sizeof(IMAGE_FILE_HEADER) + sizeof(WORD) > bytes.size())
    {
        outError = std::format(L"'{}' has a truncated PE header.", pathText);
        return false;
    }

    const auto* signature = reinterpret_cast<const DWORD*>(bytes.data() + ntHeaderOffset);
    if (*signature != IMAGE_NT_SIGNATURE)
    {
        outError = std::format(L"'{}' is missing the NT signature.", pathText);
        return false;
    }

    const size_t optionalHeaderOffset = ntHeaderOffset + sizeof(DWORD) + sizeof(IMAGE_FILE_HEADER);
    const auto* optionalMagic         = reinterpret_cast<const WORD*>(bytes.data() + optionalHeaderOffset);
    if (*optionalMagic == IMAGE_NT_OPTIONAL_HDR32_MAGIC)
    {
        if (ntHeaderOffset + sizeof(IMAGE_NT_HEADERS32) > bytes.size())
        {
            outError = std::format(L"'{}' has a truncated PE32 header.", pathText);
            return false;
        }

        const auto* ntHeaders = reinterpret_cast<const IMAGE_NT_HEADERS32*>(bytes.data() + ntHeaderOffset);
        outSubsystem          = ntHeaders->OptionalHeader.Subsystem;
        return true;
    }

    if (*optionalMagic == IMAGE_NT_OPTIONAL_HDR64_MAGIC)
    {
        if (ntHeaderOffset + sizeof(IMAGE_NT_HEADERS64) > bytes.size())
        {
            outError = std::format(L"'{}' has a truncated PE32+ header.", pathText);
            return false;
        }

        const auto* ntHeaders = reinterpret_cast<const IMAGE_NT_HEADERS64*>(bytes.data() + ntHeaderOffset);
        outSubsystem          = ntHeaders->OptionalHeader.Subsystem;
        return true;
    }

    outError = std::format(L"'{}' has an unknown optional header magic 0x{:04X}.", pathText, *optionalMagic);
    return false;
}

class ForegroundSearchServiceProcess final
{
public:
    ForegroundSearchServiceProcess()                                                 = default;
    ForegroundSearchServiceProcess(const ForegroundSearchServiceProcess&)            = delete;
    ForegroundSearchServiceProcess& operator=(const ForegroundSearchServiceProcess&) = delete;
    ~ForegroundSearchServiceProcess()
    {
        Stop();
    }

    [[nodiscard]] bool Start(std::wstring_view pipeName,
                             uint32_t disconnectAfterBatches,
                             uint32_t protocolVersion,
                             bool waitForReady,
                             std::wstring& outError,
                             bool captureOutput               = false,
                             std::wstring_view extraArguments = {}) noexcept
    {
        outError.clear();
        _capturedOutput.clear();

        const std::filesystem::path servicePath = GetSiblingExecutablePath(L"RedSalamanderSearchService.exe");
        std::error_code existsEc;
        const bool serviceExists = ! servicePath.empty() && std::filesystem::exists(servicePath, existsEc);
        if (! serviceExists)
        {
            outError = std::format(L"Service executable not found: {}", servicePath.wstring());
            return false;
        }

        _pipeName        = std::wstring(pipeName);
        _protocolVersion = protocolVersion;

        std::wstring commandLine =
            std::format(L"\"{}\" --run-foreground --pipe-name=\"{}\" --protocol-version={}", servicePath.wstring(), _pipeName, protocolVersion);
        if (disconnectAfterBatches != 0u)
        {
            commandLine.append(std::format(L" --disconnect-after-batches={}", disconnectAfterBatches));
        }
        if (! extraArguments.empty())
        {
            commandLine.push_back(L' ');
            commandLine.append(extraArguments);
        }

        SECURITY_ATTRIBUTES securityAttributes{};
        securityAttributes.nLength              = sizeof(securityAttributes);
        securityAttributes.bInheritHandle       = TRUE;
        securityAttributes.lpSecurityDescriptor = nullptr;

        if (captureOutput)
        {
            if (! CreateCaptureFile(securityAttributes, outError))
            {
                return false;
            }
        }
        if (! SetClientMissingPipeRetryOverride(outError))
        {
            return false;
        }

        STARTUPINFOW startupInfo{};
        startupInfo.cb = sizeof(startupInfo);
        if (captureOutput)
        {
            startupInfo.dwFlags    = STARTF_USESTDHANDLES;
            startupInfo.hStdInput  = ::GetStdHandle(STD_INPUT_HANDLE);
            startupInfo.hStdOutput = _stdoutCaptureFile.get();
            startupInfo.hStdError  = _stdoutCaptureFile.get();
        }

        if (! CreateKillOnCloseJob(outError))
        {
            RestoreClientMissingPipeRetryOverride();
            return false;
        }

        PROCESS_INFORMATION processInfo{};
        if (::CreateProcessW(nullptr,
                             commandLine.data(),
                             nullptr,
                             nullptr,
                             captureOutput ? TRUE : FALSE,
                             CREATE_SUSPENDED | CREATE_NO_WINDOW,
                             nullptr,
                             nullptr,
                             &startupInfo,
                             &processInfo) == 0)
        {
            outError = std::format(L"CreateProcessW failed. error={}", GetLastError());
            _job.reset();
            RestoreClientMissingPipeRetryOverride();
            return false;
        }

        wil::unique_handle process(processInfo.hProcess);
        wil::unique_handle thread(processInfo.hThread);
        if (::AssignProcessToJobObject(_job.get(), process.get()) == 0)
        {
            outError = std::format(L"AssignProcessToJobObject failed for foreground search service JobObject. error={}", GetLastError());
            static_cast<void>(::TerminateProcess(process.get(), 1u));
            static_cast<void>(::WaitForSingleObject(process.get(), 2000u));
            _job.reset();
            RestoreClientMissingPipeRetryOverride();
            return false;
        }
        AppendCompareSelfTestTraceLine(L"Foreground search service JobObject assigned.");

        if (::ResumeThread(thread.get()) == static_cast<DWORD>(-1))
        {
            outError = std::format(L"ResumeThread failed for foreground search service. error={}", GetLastError());
            static_cast<void>(::TerminateProcess(process.get(), 1u));
            static_cast<void>(::WaitForSingleObject(process.get(), 2000u));
            _job.reset();
            RestoreClientMissingPipeRetryOverride();
            return false;
        }

        _process = std::move(process);
        _thread  = std::move(thread);
        if (! waitForReady)
        {
            return true;
        }

        return WaitUntilReady(outError);
    }

    void Stop() noexcept
    {
        if (_process)
        {
            DWORD exitCode       = STILL_ACTIVE;
            const bool hasExited = HasExited(exitCode);
            if (! hasExited && _protocolVersion == SearchServiceBroker::kProtocolVersion && ! _pipeName.empty())
            {
                if (SUCCEEDED(SearchServiceBroker::RequestShutdown(_pipeName, 500u)))
                {
                    static_cast<void>(::WaitForSingleObject(_process.get(), 2000u));
                }
            }

            if (! HasExited(exitCode))
            {
                static_cast<void>(::TerminateProcess(_process.get(), 0u));
                static_cast<void>(::WaitForSingleObject(_process.get(), 2000u));
            }
        }
        _thread.reset();
        _process.reset();
        _job.reset();
        _stdoutCaptureFile.reset();
        DeleteCapturedOutputFile();
        _capturedOutput.clear();
        _pipeName.clear();
        _protocolVersion = 0u;
        RestoreClientMissingPipeRetryOverride();
    }

    [[nodiscard]] bool KillWithJobAndWaitForExit(DWORD timeoutMs, std::wstring& outError) noexcept
    {
        outError.clear();
        if (! _process || ! _job)
        {
            outError = L"Foreground search service process or JobObject is unavailable.";
            return false;
        }

        // Closing the kill-on-close JobObject models an abrupt owner exit while keeping process cleanup RAII-owned.
        _job.reset();
        const DWORD waitResult = ::WaitForSingleObject(_process.get(), timeoutMs);
        if (waitResult != WAIT_OBJECT_0)
        {
            outError = waitResult == WAIT_TIMEOUT
                           ? L"Timed out waiting for the killed foreground search service process to exit."
                           : std::format(L"WaitForSingleObject failed after closing the foreground service JobObject. error={}", ::GetLastError());
            return false;
        }

        DWORD exitCode = STILL_ACTIVE;
        if (::GetExitCodeProcess(_process.get(), &exitCode) == 0 || exitCode == STILL_ACTIVE)
        {
            outError = std::format(L"Foreground search service did not report a terminal exit code after JobObject close. error={}", ::GetLastError());
            return false;
        }

        _thread.reset();
        _process.reset();
        _stdoutCaptureFile.reset();
        DeleteCapturedOutputFile();
        _capturedOutput.clear();
        _pipeName.clear();
        _protocolVersion = 0u;
        RestoreClientMissingPipeRetryOverride();
        return true;
    }

    [[nodiscard]] bool ShutdownAndWaitForExitAndCapture(DWORD timeoutMs, std::string& outOutput, std::wstring& outError) noexcept
    {
        outOutput.clear();
        outError.clear();

        if (! _process)
        {
            outError = L"Foreground search service process is not running.";
            return false;
        }

        const ULONGLONG shutdownStartTick = ::GetTickCount64();
        DWORD exitCode                    = STILL_ACTIVE;
        HRESULT shutdownHr                = S_OK;
        if (! HasExited(exitCode))
        {
            shutdownHr = SearchServiceBroker::RequestShutdown(_pipeName, timeoutMs);
        }

        const ULONGLONG shutdownElapsedMs = ::GetTickCount64() - shutdownStartTick;
        const DWORD remainingTimeoutMs    = shutdownElapsedMs >= timeoutMs ? 0u : timeoutMs - static_cast<DWORD>(shutdownElapsedMs);
        const DWORD waitResult            = ::WaitForSingleObject(_process.get(), remainingTimeoutMs);
        if (waitResult == WAIT_TIMEOUT)
        {
            outError = FAILED(shutdownHr) ? std::format(L"Foreground search service graceful shutdown failed and the process did not exit. hr=0x{:08X}",
                                                        static_cast<unsigned long>(shutdownHr))
                                          : L"Timed out waiting for the foreground search service process to exit.";
            return false;
        }
        if (waitResult != WAIT_OBJECT_0)
        {
            outError = std::format(L"WaitForSingleObject failed. error={}", GetLastError());
            return false;
        }

        if (::GetExitCodeProcess(_process.get(), &exitCode) == 0)
        {
            outError = std::format(L"GetExitCodeProcess failed after foreground search service shutdown. error={}", GetLastError());
            return false;
        }
        if (exitCode != 0u)
        {
            outError = std::format(L"Foreground search service exited with code {} after graceful shutdown.", exitCode);
            return false;
        }
        if (! DrainCapturedOutput(outError))
        {
            return false;
        }

        outOutput = _capturedOutput;
        _thread.reset();
        _process.reset();
        _job.reset();
        _pipeName.clear();
        _protocolVersion = 0u;
        RestoreClientMissingPipeRetryOverride();
        return true;
    }

    [[nodiscard]] bool HasExited(DWORD& outExitCode) const noexcept
    {
        outExitCode = STILL_ACTIVE;
        if (! _process)
        {
            return false;
        }

        if (::GetExitCodeProcess(_process.get(), &outExitCode) == 0)
        {
            outExitCode = STILL_ACTIVE;
            return false;
        }

        return outExitCode != STILL_ACTIVE;
    }

    [[nodiscard]] std::wstring TryCaptureExitedOutputForFailure() noexcept
    {
        DWORD exitCode = STILL_ACTIVE;
        if (! HasExited(exitCode))
        {
            return {};
        }

        std::wstring captureError;
        if (! DrainCapturedOutput(captureError))
        {
            return std::format(L" serviceExitCode={} outputCaptureError='{}'", exitCode, captureError);
        }

        std::wstring output(_capturedOutput.begin(), _capturedOutput.end());
        if (output.size() > 2048u)
        {
            output.resize(2048u);
            output.append(L"...<truncated>");
        }

        return std::format(L" serviceExitCode={} output='{}'", exitCode, output);
    }

private:
    [[nodiscard]] bool CreateKillOnCloseJob(std::wstring& outError) noexcept
    {
        _job.reset(::CreateJobObjectW(nullptr, nullptr));
        if (! _job)
        {
            outError = std::format(L"CreateJobObjectW failed for foreground search service JobObject. error={}", GetLastError());
            return false;
        }

        JOBOBJECT_EXTENDED_LIMIT_INFORMATION limits{};
        limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
        if (::SetInformationJobObject(_job.get(), JobObjectExtendedLimitInformation, &limits, sizeof(limits)) == 0)
        {
            outError = std::format(L"SetInformationJobObject failed for foreground search service JobObject. error={}", GetLastError());
            _job.reset();
            return false;
        }

        return true;
    }

    [[nodiscard]] bool WaitForPipeReady(std::wstring& outError) noexcept
    {
        if (_pipeName.empty())
        {
            outError = L"Foreground search service pipe name is empty.";
            return false;
        }

        for (int attempt = 0; attempt < 50; ++attempt)
        {
            if (_process && ::WaitForSingleObject(_process.get(), 0u) == WAIT_OBJECT_0)
            {
                DWORD exitCode = 0u;
                static_cast<void>(::GetExitCodeProcess(_process.get(), &exitCode));
                outError = std::format(L"Service process exited before pipe readiness. exitCode={}", exitCode);
                return false;
            }

            if (::WaitNamedPipeW(_pipeName.c_str(), 50u) != 0)
            {
                return true;
            }

            const DWORD error = ::GetLastError();
            if (error != ERROR_FILE_NOT_FOUND && error != ERROR_SEM_TIMEOUT && error != ERROR_PIPE_BUSY)
            {
                outError = std::format(L"WaitNamedPipeW failed while waiting for the foreground search service pipe. error={}", error);
                return false;
            }

            std::this_thread::sleep_for(std::chrono::milliseconds(25));
        }

        outError = L"Timed out waiting for the foreground search service pipe.";
        return false;
    }

    [[nodiscard]] bool WaitUntilReady(std::wstring& outError) noexcept
    {
        if (! WaitForPipeReady(outError))
        {
            outError.append(TryCaptureExitedOutputForFailure());
            return false;
        }

        HRESULT lastHr = HRESULT_FROM_WIN32(ERROR_TIMEOUT);
        std::wstring lastPipeName;
        const auto deadline =
            std::chrono::steady_clock::now() + std::chrono::milliseconds{static_cast<std::chrono::milliseconds::rep>(SelfTest::ScaleTimeout(5'000))};
        while (std::chrono::steady_clock::now() < deadline)
        {
            DWORD exitCode = STILL_ACTIVE;
            if (HasExited(exitCode))
            {
                outError = std::format(L"Service process exited before status readiness. exitCode={}{}", exitCode, TryCaptureExitedOutputForFailure());
                return false;
            }

            SearchServiceBroker::ServiceStatus status{};
            lastHr = SearchServiceBroker::GetStatus(status);
            if (SUCCEEDED(lastHr))
            {
                lastPipeName = status.pipeName;
                if (EqualsIgnoreCase(status.pipeName, _pipeName))
                {
                    return true;
                }
            }

            std::this_thread::sleep_for(std::chrono::milliseconds(25));
        }

        outError = std::format(L"Timed out waiting for the intended foreground search service status. expectedPipe='{}' lastPipe='{}' lastHr=0x{:08X}",
                               _pipeName,
                               lastPipeName,
                               static_cast<unsigned long>(lastHr));
        outError.append(TryCaptureExitedOutputForFailure());
        return false;
    }

    [[nodiscard]] bool DrainCapturedOutput(std::wstring& outError) noexcept
    {
        if (! _stdoutCaptureFile)
        {
            return true;
        }

        LARGE_INTEGER begin{};
        if (::SetFilePointerEx(_stdoutCaptureFile.get(), begin, nullptr, FILE_BEGIN) == 0)
        {
            outError = std::format(L"SetFilePointerEx failed. error={}", GetLastError());
            return false;
        }

        std::array<char, 4096> buffer{};
        for (;;)
        {
            DWORD bytesRead = 0u;
            if (::ReadFile(_stdoutCaptureFile.get(), buffer.data(), static_cast<DWORD>(buffer.size()), &bytesRead, nullptr) == 0)
            {
                const DWORD error = ::GetLastError();
                outError          = std::format(L"ReadFile failed. error={}", error);
                return false;
            }

            if (bytesRead == 0u)
            {
                break;
            }

            try
            {
                _capturedOutput.append(buffer.data(), buffer.data() + bytesRead);
            }
            catch (const std::bad_alloc&)
            {
                std::terminate();
            }
            catch (const std::exception&)
            {
                // Mandatory: self-test helper is used from noexcept tests. Convert output failures into a test error.
                outError = L"Foreground search service output capture failed with std::exception.";
                return false;
            }
        }

        _stdoutCaptureFile.reset();
        DeleteCapturedOutputFile();
        return true;
    }

    [[nodiscard]] bool CreateCaptureFile(const SECURITY_ATTRIBUTES& securityAttributes, std::wstring& outError) noexcept
    {
        DeleteCapturedOutputFile();

        const SelfTest::TestSandbox sandbox = SelfTest::AcquireTestSandbox(SelfTest::SelfTestSuite::CompareDirectories, L"foreground_search_service_stdout");
        if (! sandbox.IsValid())
        {
            outError = L"Failed to acquire TestSandbox for foreground search service stdout capture.";
            return false;
        }

        for (uint32_t attempt = 0u; attempt < 32u; ++attempt)
        {
            const std::filesystem::path capturePath =
                sandbox.root / std::format(L"stdout-{}-{}-{}-{}.tmp", GetCurrentProcessId(), GetCurrentThreadId(), GetTickCount64(), attempt);

            _stdoutCaptureFile.reset(::CreateFileW(capturePath.c_str(),
                                                   GENERIC_READ | GENERIC_WRITE,
                                                   FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                                                   const_cast<SECURITY_ATTRIBUTES*>(&securityAttributes),
                                                   CREATE_NEW,
                                                   FILE_ATTRIBUTE_TEMPORARY | FILE_FLAG_SEQUENTIAL_SCAN,
                                                   nullptr));
            if (_stdoutCaptureFile)
            {
                _capturedOutputPath = capturePath.wstring();
                return true;
            }

            const DWORD error = GetLastError();
            if (error == ERROR_FILE_EXISTS || error == ERROR_ALREADY_EXISTS)
            {
                continue;
            }

            outError = std::format(L"CreateFileW failed for foreground search service stdout capture. error={}", error);
            return false;
        }

        outError = L"Failed to allocate a unique foreground search service stdout capture file in TestSandbox.";
        return false;
    }

    [[nodiscard]] bool SetClientMissingPipeRetryOverride(std::wstring& outError) noexcept
    {
        if (_clientMissingPipeRetryOverrideSet)
        {
            return true;
        }

        _previousClientMissingPipeRetryOverride = GetEnvVarTrimmed(SearchServiceBroker::kClientMissingPipeRetryMsEnvVar);
        if (::SetEnvironmentVariableW(SearchServiceBroker::kClientMissingPipeRetryMsEnvVar, L"5000") == 0)
        {
            outError = std::format(L"Failed to set {}. error={}", SearchServiceBroker::kClientMissingPipeRetryMsEnvVar, GetLastError());
            return false;
        }

        _clientMissingPipeRetryOverrideSet = true;
        return true;
    }

    void RestoreClientMissingPipeRetryOverride() noexcept
    {
        if (! _clientMissingPipeRetryOverrideSet)
        {
            return;
        }

        const wchar_t* restoreValue = _previousClientMissingPipeRetryOverride.empty() ? nullptr : _previousClientMissingPipeRetryOverride.c_str();
        static_cast<void>(::SetEnvironmentVariableW(SearchServiceBroker::kClientMissingPipeRetryMsEnvVar, restoreValue));
        _previousClientMissingPipeRetryOverride.clear();
        _clientMissingPipeRetryOverrideSet = false;
    }

    void DeleteCapturedOutputFile() noexcept
    {
        if (_capturedOutputPath.empty())
        {
            return;
        }

        std::error_code ec;
        std::filesystem::remove(_capturedOutputPath, ec);
        _capturedOutputPath.clear();
    }

    wil::unique_handle _process;
    wil::unique_handle _thread;
    wil::unique_handle _job;
    wil::unique_handle _stdoutCaptureFile;
    std::string _capturedOutput;
    std::wstring _capturedOutputPath;
    std::wstring _pipeName;
    std::wstring _previousClientMissingPipeRetryOverride;
    uint32_t _protocolVersion               = 0u;
    bool _clientMissingPipeRetryOverrideSet = false;
};

[[nodiscard]] bool WaitForSearchServiceStatusWithProcessDiagnostics(SelfTest::CaseState& state,
                                                                    SearchServiceBroker::ServiceStatus& outStatus,
                                                                    std::wstring_view expectedPipeName,
                                                                    std::wstring_view context,
                                                                    ForegroundSearchServiceProcess& serviceProcess,
                                                                    uint32_t timeoutMs = kForegroundSearchServiceReadinessTimeoutMs) noexcept
{
    const auto deadline =
        std::chrono::steady_clock::now() + std::chrono::milliseconds{static_cast<std::chrono::milliseconds::rep>(SelfTest::ScaleTimeout(timeoutMs))};
    HRESULT lastHr = HRESULT_FROM_WIN32(ERROR_TIMEOUT);
    while (std::chrono::steady_clock::now() < deadline)
    {
        SearchServiceBroker::ServiceStatus candidate{};
        lastHr = SearchServiceBroker::GetStatus(candidate);
        if (SUCCEEDED(lastHr) && (expectedPipeName.empty() || EqualsIgnoreCase(candidate.pipeName, expectedPipeName)))
        {
            outStatus = std::move(candidate);
            return true;
        }

        const std::wstring exitSummary = serviceProcess.TryCaptureExitedOutputForFailure();
        if (! exitSummary.empty())
        {
            state.Require(false,
                          std::format(L"Foreground search service exited before SearchServiceBroker::GetStatus for {}. expectedPipe='{}' lastHr=0x{:08X}{}",
                                      context,
                                      expectedPipeName,
                                      static_cast<unsigned long>(lastHr),
                                      exitSummary));
            return false;
        }

        std::this_thread::sleep_for(std::chrono::milliseconds{100});
    }

    state.Require(false,
                  std::format(L"Timed out waiting for SearchServiceBroker::GetStatus for {}. expectedPipe='{}' lastHr=0x{:08X}{}",
                              context,
                              expectedPipeName,
                              static_cast<unsigned long>(lastHr),
                              serviceProcess.TryCaptureExitedOutputForFailure()));
    return false;
}

[[nodiscard]] std::vector<std::wstring> CollectIndexedCandidateNames(const std::vector<LocalSearchIndexCore::Candidate>& candidates) noexcept
{
    std::vector<std::wstring> names;
    names.reserve(candidates.size());
    for (const auto& candidate : candidates)
    {
        names.push_back(candidate.displayName);
    }
    std::sort(names.begin(), names.end());
    return names;
}

[[nodiscard]] HRESULT CollectSqliteEnumerateNames(const std::filesystem::path& databasePath,
                                                  const SqliteIndexStore::QueryRequest& request,
                                                  std::vector<std::wstring>& outNames,
                                                  SqliteIndexStore::QueryRuntimeStats* outStats) noexcept
{
    outNames.clear();
    HRESULT hr = SqliteIndexStore::EnumerateVolume(databasePath.wstring(),
                                                   request,
                                                   nullptr,
                                                   nullptr,
                                                   [](LocalSearchIndexCore::Candidate* candidate, void* cookie) noexcept -> HRESULT
    {
        if (candidate == nullptr || cookie == nullptr)
        {
            return E_POINTER;
        }

        try
        {
            static_cast<std::vector<std::wstring>*>(cookie)->push_back(candidate->displayName);
            return S_OK;
        }
        catch (const std::bad_alloc&)
        {
            std::terminate();
        }
        catch (const std::exception&)
        {
            return E_FAIL;
        }
    },
                                                   &outNames,
                                                   outStats);
    if (FAILED(hr))
    {
        outNames.clear();
        return hr;
    }

    std::sort(outNames.begin(), outNames.end());
    return S_OK;
}

[[nodiscard]] std::vector<std::filesystem::path> CollectDirectoryFilesByExtension(const std::filesystem::path& directory, std::wstring_view extension) noexcept
{
    std::vector<std::filesystem::path> files;
    std::error_code ec;
    for (std::filesystem::directory_iterator it(directory, ec), end; ! ec && it != end; it.increment(ec))
    {
        std::error_code statusEc;
        if (! it->is_regular_file(statusEc) || statusEc)
        {
            continue;
        }

        const std::filesystem::path path = it->path();
        if (EqualsIgnoreCase(path.extension().wstring(), extension))
        {
            files.push_back(path);
        }
    }

    std::sort(files.begin(), files.end());
    return files;
}

[[nodiscard]] std::wstring DescribeDirectSqliteFreshness(const LocalSearchIndexCore::QueryStats& stats)
{
    return std::format(L"journalAvailable={} traversalSeed={} usedSqlite={} blocked={} fallback={} "
                       L"checks={} storedState={} storedJournalId={} storedNextUsn={} "
                       L"currentKnown={} currentAvailable={} currentJournalId={} currentFirstUsn={} currentNextUsn={}",
                       stats.journalAvailable,
                       stats.usedTraversalSeed,
                       stats.usedSqliteStore,
                       stats.sqliteCutoverBlocked,
                       static_cast<uint32_t>(stats.fallbackReason),
                       stats.directSqliteFreshnessChecks,
                       stats.directSqliteStoredVolumeState,
                       stats.directSqliteStoredJournalId,
                       stats.directSqliteStoredNextUsn,
                       stats.directSqliteCurrentJournalKnown,
                       stats.directSqliteCurrentJournalAvailable,
                       stats.directSqliteCurrentJournalId,
                       stats.directSqliteCurrentFirstUsn,
                       stats.directSqliteCurrentNextUsn);
}

[[nodiscard]] bool HasUsableLiveJournalSeed(const LocalSearchIndexCore::QueryStats& stats) noexcept
{
    return stats.journalAvailable && ! stats.usedTraversalSeed;
}

[[nodiscard]] std::wstring_view DirectSqliteCurrentnessSkipReason(const LocalSearchIndexCore::QueryStats& stats) noexcept
{
    if (! stats.journalAvailable)
    {
        return L"Live journal cursor unavailable; direct SQLite query cutover cannot prove currentness.";
    }
    if (stats.usedTraversalSeed)
    {
        return L"NTFS MFT enumeration unavailable; traversal-seeded SQLite roots remain currentness-unproven until a later journal-backed run.";
    }

    return {};
}

[[nodiscard]] std::optional<SqliteIndexStore::VolumeInfo> ArmExactReadySqliteCursorForSelfTest(SelfTest::CaseState& state,
                                                                                               LocalSearchIndexCore::Repository& repository,
                                                                                               const std::filesystem::path& sqlitePath,
                                                                                               const std::filesystem::path& requestedRoot,
                                                                                               std::wstring_view label) noexcept
{
    SqliteIndexStore::VolumeInfo stored{};
    const HRESULT hr = SqliteIndexStore::InspectVolume(sqlitePath.wstring(), requestedRoot.wstring(), stored);
    state.Require(SUCCEEDED(hr) && stored.state == SqliteIndexStore::kVolumeStateReady && stored.journalId != 0u && stored.nextUsn != 0u,
                  std::format(L"{} requires a persisted Ready requested volume with a nonzero cursor; inspect=0x{:08X} state={} journal={} nextUsn={}.",
                              label,
                              static_cast<unsigned long>(hr),
                              stored.state,
                              stored.journalId,
                              stored.nextUsn));
    if (! state.failure.empty())
        return std::nullopt;

    // The one-shot thread-local probe is consumed by this next direct query's
    // preflight. This supplies the exact persisted cursor, not a bypass of the
    // production Ready/ID/range/equality checks.
    repository.SetNextJournalStateForTests(stored.journalId, 0u, stored.nextUsn);
    return stored;
}

[[nodiscard]] bool MatchesExactReadySqliteCursorForSelfTest(const LocalSearchIndexCore::QueryStats& stats, const SqliteIndexStore::VolumeInfo& stored) noexcept
{
    return stats.directSqliteFreshnessChecks == 1u && stats.directSqliteStoredVolumeState == SqliteIndexStore::kVolumeStateReady &&
           stats.directSqliteCurrentJournalKnown && stats.directSqliteCurrentJournalAvailable && stats.directSqliteStoredJournalId == stored.journalId &&
           stats.directSqliteCurrentJournalId == stored.journalId && stats.directSqliteStoredNextUsn == stored.nextUsn &&
           stats.directSqliteCurrentNextUsn == stored.nextUsn;
}

// Foreground stdout comes from the service lifecycle reporter, not the Debug sink.
// Keep all fallback facts on one completion line, so an unrelated event cannot satisfy a query assertion.
[[nodiscard]] bool HasSqliteFallbackCompletion(std::string_view output, uint32_t warningFlags)
{
    const std::string expectedWarnings = std::format("warnings=0x{:08X}", warningFlags);
    while (! output.empty())
    {
        const size_t newline = output.find('\n');
        const auto line      = output.substr(0u, newline);
        if (line.contains("Query completed") && line.contains("search=\"live-scan (sqlite-failure)") && line.contains(expectedWarnings))
        {
            return true;
        }
        if (newline == std::string_view::npos)
        {
            break;
        }
        output.remove_prefix(newline + 1u);
    }
    return false;
}

[[nodiscard]] HRESULT RunIndexedNameQuery(LocalSearchIndexCore::Repository& repository,
                                          std::wstring_view rootPath,
                                          std::wstring_view namePattern,
                                          FileSystemSearchNameMode nameMode,
                                          LocalSearchIndexCore::QueryStats& outStats,
                                          std::vector<LocalSearchIndexCore::Candidate>& outCandidates,
                                          LocalSearchIndexCore::CancelCheckFn cancelCheck = nullptr,
                                          void* cancelCookie                              = nullptr) noexcept
{
    LocalSearchIndexCore::QueryPlan plan{};
    plan.rootPath           = std::wstring(rootPath);
    plan.namePattern        = std::wstring(namePattern);
    plan.nameMode           = nameMode;
    plan.matchCaseName      = false;
    plan.recursive          = true;
    plan.includeFiles       = true;
    plan.includeDirectories = false;
    plan.maxResults         = 0u;

    // Mirror the production caller's synchronous borrowed-expression contract.
    std::optional<std::wregex> nameRegex;
    if (nameMode == FILESYSTEM_SEARCH_NAME_REGEX)
    {
        try
        {
            nameRegex.emplace(plan.namePattern, std::regex_constants::ECMAScript | std::regex_constants::icase);
            plan.compiledNameRegex = &nameRegex.value();
        }
        catch (const std::regex_error&)
        {
            Debug::Error(L"RunIndexedNameQuery: invalid regex fixture.");
            return E_INVALIDARG;
        }
    }

    return repository.Query(plan, cancelCheck, cancelCookie, outCandidates, &outStats);
}

[[nodiscard]] HRESULT RunIndexedNameQuery(LocalSearchIndexCore::Repository& repository,
                                          std::wstring_view rootPath,
                                          std::wstring_view namePattern,
                                          LocalSearchIndexCore::QueryStats& outStats,
                                          std::vector<LocalSearchIndexCore::Candidate>& outCandidates) noexcept
{
    return RunIndexedNameQuery(repository, rootPath, namePattern, FILESYSTEM_SEARCH_NAME_WILDCARD, outStats, outCandidates);
}

[[nodiscard]] bool ExecuteSqliteScript(const std::filesystem::path& databasePath, std::string_view script, std::wstring& outError) noexcept
{
    outError.clear();

    sqlite3* rawDb               = nullptr;
    const std::u8string utf8Path = databasePath.u8string();
    if (sqlite3_open_v2(reinterpret_cast<const char*>(utf8Path.c_str()), &rawDb, SQLITE_OPEN_READWRITE | SQLITE_OPEN_CREATE | SQLITE_OPEN_NOMUTEX, nullptr) !=
        SQLITE_OK)
    {
        const auto* message = (rawDb != nullptr) ? static_cast<const wchar_t*>(sqlite3_errmsg16(rawDb)) : nullptr;
        outError            = std::format(L"sqlite3_open_v2 failed for '{}': {}", databasePath.wstring(), (message != nullptr) ? message : L"<unknown>");
        if (rawDb != nullptr)
        {
            static_cast<void>(sqlite3_close(rawDb));
        }
        return false;
    }

    const auto closeDb = wil::scope_exit([&]() noexcept { static_cast<void>(sqlite3_close(rawDb)); });

    char* errorText        = nullptr;
    const int sqliteResult = sqlite3_exec(rawDb, script.data(), nullptr, nullptr, &errorText);
    const auto freeError   = wil::scope_exit([&]() noexcept
    {
        if (errorText != nullptr)
        {
            sqlite3_free(errorText);
        }
    });

    if (sqliteResult != SQLITE_OK)
    {
        std::wstring message;
        if (errorText != nullptr)
        {
            message = Common::Strings::Utf16FromUtf8ReplacingInvalid(errorText);
        }

        if (message.empty())
        {
            const auto* fallback = static_cast<const wchar_t*>(sqlite3_errmsg16(rawDb));
            message              = (fallback != nullptr) ? std::wstring(fallback) : std::wstring(L"<unknown>");
        }

        outError = std::format(L"sqlite3_exec failed for '{}': code={} message='{}'", databasePath.wstring(), sqliteResult, message);
        return false;
    }

    return true;
}

[[nodiscard]] bool QuerySqliteSingleInt64(const std::filesystem::path& databasePath, std::string_view sql, uint64_t& outValue, std::wstring& outError) noexcept
{
    outError.clear();
    outValue = 0u;

    sqlite3* rawDb               = nullptr;
    const std::u8string utf8Path = databasePath.u8string();
    if (sqlite3_open_v2(reinterpret_cast<const char*>(utf8Path.c_str()), &rawDb, SQLITE_OPEN_READONLY | SQLITE_OPEN_NOMUTEX, nullptr) != SQLITE_OK)
    {
        const auto* message = (rawDb != nullptr) ? static_cast<const wchar_t*>(sqlite3_errmsg16(rawDb)) : nullptr;
        outError            = std::format(L"sqlite3_open_v2 failed for '{}': {}", databasePath.wstring(), (message != nullptr) ? message : L"<unknown>");
        if (rawDb != nullptr)
        {
            static_cast<void>(sqlite3_close(rawDb));
        }
        return false;
    }

    const auto closeDb = wil::scope_exit([&]() noexcept { static_cast<void>(sqlite3_close(rawDb)); });

    sqlite3_stmt* rawStatement = nullptr;
    const int prepareResult    = sqlite3_prepare_v2(rawDb, sql.data(), static_cast<int>(sql.size()), &rawStatement, nullptr);
    if (prepareResult != SQLITE_OK)
    {
        const auto* message = static_cast<const wchar_t*>(sqlite3_errmsg16(rawDb));
        outError            = std::format(
            L"sqlite3_prepare_v2 failed for '{}': code={} message='{}'", databasePath.wstring(), prepareResult, (message != nullptr) ? message : L"<unknown>");
        return false;
    }

    const auto finalizeStatement = wil::scope_exit([&]() noexcept
    {
        if (rawStatement != nullptr)
        {
            static_cast<void>(sqlite3_finalize(rawStatement));
        }
    });

    const int stepResult = sqlite3_step(rawStatement);
    if (stepResult != SQLITE_ROW)
    {
        const auto* message = static_cast<const wchar_t*>(sqlite3_errmsg16(rawDb));
        outError            = std::format(
            L"sqlite3_step failed for '{}': code={} message='{}'", databasePath.wstring(), stepResult, (message != nullptr) ? message : L"<unknown>");
        return false;
    }

    outValue = static_cast<uint64_t>(sqlite3_column_int64(rawStatement, 0));
    return true;
}

[[nodiscard]] bool CreateInformations(const wil::com_ptr<IFileSystem>& fs, wil::com_ptr<IInformations>& outInfo) noexcept
{
    outInfo.reset();
    if (! fs)
    {
        return false;
    }

    const HRESULT hr = fs->QueryInterface(__uuidof(IInformations), outInfo.put_void());
    return SUCCEEDED(hr) && static_cast<bool>(outInfo);
}

[[nodiscard]] bool CreateFileSystemDirectoryOperations(const wil::com_ptr<IFileSystem>& fs, wil::com_ptr<IFileSystemDirectoryOperations>& outOps) noexcept
{
    outOps.reset();
    if (! fs)
    {
        return false;
    }

    const HRESULT hr = fs->QueryInterface(__uuidof(IFileSystemDirectoryOperations), outOps.put_void());
    return SUCCEEDED(hr) && static_cast<bool>(outOps);
}

[[nodiscard]] bool EnsureDirectoryExistsFsOps(const wil::com_ptr<IFileSystemDirectoryOperations>& ops, const std::filesystem::path& path) noexcept
{
    if (! ops)
    {
        return false;
    }

    const std::filesystem::path normalized = path.lexically_normal();
    std::filesystem::path current          = normalized.root_path();
    for (const auto& part : normalized.relative_path())
    {
        current /= part;
        const HRESULT hr = ops->CreateDirectory(current.c_str());
        if (SUCCEEDED(hr) || hr == HRESULT_FROM_WIN32(ERROR_ALREADY_EXISTS))
        {
            continue;
        }
        return false;
    }

    return true;
}

[[nodiscard]] bool WriteFileBytesFsIo(const wil::com_ptr<IFileSystemIO>& io, const std::filesystem::path& path, const void* data, size_t sizeBytes) noexcept
{
    if (! io || ! data)
    {
        return false;
    }

    if (sizeBytes > static_cast<size_t>(std::numeric_limits<unsigned long>::max()))
    {
        return false;
    }

    wil::com_ptr<IFileWriter> writer;
    const HRESULT createHr = io->CreateFileWriter(path.c_str(), FILESYSTEM_FLAG_NONE, writer.put());
    if (FAILED(createHr) || ! writer)
    {
        return false;
    }

    unsigned long written = 0;
    const HRESULT writeHr = writer->Write(data, static_cast<unsigned long>(sizeBytes), &written);
    if (FAILED(writeHr) || written != static_cast<unsigned long>(sizeBytes))
    {
        return false;
    }

    return SUCCEEDED(writer->Commit());
}

[[nodiscard]] bool WriteFileTextFsIo(const wil::com_ptr<IFileSystemIO>& io, const std::filesystem::path& path, std::string_view text) noexcept
{
    return WriteFileBytesFsIo(io, path, text.data(), text.size());
}

[[nodiscard]] std::wstring ToPluginPathText(const std::filesystem::path& path) noexcept
{
    return path.generic_wstring();
}

[[nodiscard]] std::wstring JoinPluginPathForSelfTest(std::wstring_view base, std::wstring_view leaf) noexcept
{
    std::wstring result = NormalizePluginPathForSelfTest(base);
    if (result.empty())
    {
        return {};
    }

    if (! leaf.empty())
    {
        if (result.back() != L'/')
        {
            result.push_back(L'/');
        }
        result.append(leaf);
    }

    return NormalizePluginPathForSelfTest(result);
}

[[nodiscard]] std::wstring MakeConnectionPathForSelfTest(std::wstring_view profileName, std::wstring_view pluginPath) noexcept
{
    if (profileName.empty() || pluginPath.empty() || pluginPath.front() != L'/')
    {
        return {};
    }

    return std::format(L"/@conn:{}{}", profileName, pluginPath);
}

[[nodiscard]] bool PathExistsFsIo(const wil::com_ptr<IFileSystemIO>& io, const std::filesystem::path& path, unsigned long* attributes = nullptr) noexcept
{
    if (! io)
    {
        return false;
    }

    unsigned long attrs           = 0;
    const std::wstring pluginPath = ToPluginPathText(path);
    const HRESULT hr              = io->GetAttributes(pluginPath.c_str(), &attrs);
    if (FAILED(hr))
    {
        return false;
    }

    if (attributes)
    {
        *attributes = attrs;
    }
    return true;
}

[[nodiscard]] std::filesystem::path GetWorkspaceRootFromSourcePath() noexcept
{
    std::filesystem::path candidate = std::filesystem::path(__FILE__).parent_path();
    for (int i = 0; i < 10 && ! candidate.empty(); ++i)
    {
        std::error_code ec;
        if (std::filesystem::exists(candidate / L"RedSalamander.sln", ec) && ! ec &&
            std::filesystem::exists(candidate / L"Plugins" / L"FileSystem7z" / L"Tests" / L"Tests.zip", ec) && ! ec)
        {
            return candidate;
        }

        if (! candidate.has_parent_path() || candidate.parent_path() == candidate)
        {
            break;
        }
        candidate = candidate.parent_path();
    }

    return std::filesystem::path(__FILE__).parent_path().parent_path().parent_path().parent_path();
}

[[nodiscard]] std::optional<std::wstring> FindFirstRegularEntryPath(const wil::com_ptr<IFileSystem>& fs, std::wstring_view rootPath) noexcept
{
    if (! fs || rootPath.empty())
    {
        return std::nullopt;
    }

    std::vector<std::wstring> pending{std::wstring(rootPath)};
    while (! pending.empty())
    {
        const std::wstring current = std::move(pending.back());
        pending.pop_back();

        wil::com_ptr<IFilesInformation> info;
        const HRESULT hr = fs->ReadDirectoryInfo(current.c_str(), info.put());
        if (FAILED(hr) || ! info)
        {
            continue;
        }

        FileInfo* head = nullptr;
        if (FAILED(info->GetBuffer(&head)) || head == nullptr)
        {
            continue;
        }

        for (FileInfo* entry = head; entry != nullptr;)
        {
            if (entry->FileNameSize >= sizeof(wchar_t))
            {
                const size_t charCount = entry->FileNameSize / sizeof(wchar_t);
                std::wstring path(current);
                if (! path.empty() && path.back() != L'/')
                {
                    path.push_back(L'/');
                }
                path.append(entry->FileName, entry->FileName + charCount);

                const bool isDirectory = (entry->FileAttributes & FILE_ATTRIBUTE_DIRECTORY) != 0;
                if (! isDirectory)
                {
                    return path;
                }

                pending.push_back(std::move(path));
            }

            if (entry->NextEntryOffset == 0)
            {
                break;
            }

            entry = reinterpret_cast<FileInfo*>(reinterpret_cast<std::byte*>(entry) + entry->NextEntryOffset);
        }
    }

    return std::nullopt;
}

enum class DirectorySizeCallbackMode : uint8_t
{
    Success,
    FailProgress,
    FailCancel,
    Cancel,
};

constexpr HRESULT kDirectorySizeProgressFailureHr = HRESULT_FROM_WIN32(ERROR_RETRY);
constexpr HRESULT kDirectorySizeCancelFailureHr   = E_ACCESSDENIED;

class RecordingDirectorySizeCallback final : public IFileSystemDirectorySizeCallback
{
public:
    explicit RecordingDirectorySizeCallback(DirectorySizeCallbackMode mode) noexcept : _mode(mode)
    {
    }

    RecordingDirectorySizeCallback(const RecordingDirectorySizeCallback&)            = delete;
    RecordingDirectorySizeCallback(RecordingDirectorySizeCallback&&)                 = delete;
    RecordingDirectorySizeCallback& operator=(const RecordingDirectorySizeCallback&) = delete;
    RecordingDirectorySizeCallback& operator=(RecordingDirectorySizeCallback&&)      = delete;

    HRESULT STDMETHODCALLTYPE DirectorySizeProgress(uint64_t scannedEntries,
                                                    uint64_t totalBytes,
                                                    uint64_t fileCount,
                                                    uint64_t directoryCount,
                                                    const wchar_t* currentPath,
                                                    [[maybe_unused]] void* cookie) noexcept override
    {
        _progressCalls.fetch_add(1u, std::memory_order_relaxed);
        _lastScannedEntries.store(scannedEntries, std::memory_order_release);
        _lastTotalBytes.store(totalBytes, std::memory_order_release);
        _lastFileCount.store(fileCount, std::memory_order_release);
        _lastDirectoryCount.store(directoryCount, std::memory_order_release);

        if (currentPath == nullptr)
        {
            _nullPathProgressCalls.fetch_add(1u, std::memory_order_relaxed);
        }

        if (_mode == DirectorySizeCallbackMode::FailProgress)
        {
            return kDirectorySizeProgressFailureHr;
        }

        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE DirectorySizeShouldCancel(BOOL* pCancel, [[maybe_unused]] void* cookie) noexcept override
    {
        if (pCancel == nullptr)
        {
            return E_POINTER;
        }

        _cancelCalls.fetch_add(1u, std::memory_order_relaxed);

        if (_mode == DirectorySizeCallbackMode::FailCancel)
        {
            return kDirectorySizeCancelFailureHr;
        }

        *pCancel = (_mode == DirectorySizeCallbackMode::Cancel) ? TRUE : FALSE;
        return S_OK;
    }

    [[nodiscard]] uint32_t ProgressCalls() const noexcept
    {
        return _progressCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint32_t CancelCalls() const noexcept
    {
        return _cancelCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint32_t NullPathProgressCalls() const noexcept
    {
        return _nullPathProgressCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint64_t LastTotalBytes() const noexcept
    {
        return _lastTotalBytes.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint64_t LastFileCount() const noexcept
    {
        return _lastFileCount.load(std::memory_order_acquire);
    }

    [[nodiscard]] uint64_t LastDirectoryCount() const noexcept
    {
        return _lastDirectoryCount.load(std::memory_order_acquire);
    }

private:
    DirectorySizeCallbackMode _mode = DirectorySizeCallbackMode::Success;
    std::atomic<uint32_t> _progressCalls{0};
    std::atomic<uint32_t> _cancelCalls{0};
    std::atomic<uint32_t> _nullPathProgressCalls{0};
    std::atomic<uint64_t> _lastScannedEntries{0};
    std::atomic<uint64_t> _lastTotalBytes{0};
    std::atomic<uint64_t> _lastFileCount{0};
    std::atomic<uint64_t> _lastDirectoryCount{0};
};

[[nodiscard]] bool ValidateDirectorySizeCallbackContract(SelfTest::CaseState& state,
                                                         IFileSystemDirectoryOperations* dirOps,
                                                         const std::wstring& path,
                                                         FileSystemFlags flags = FILESYSTEM_FLAG_NONE) noexcept
{
    if (dirOps == nullptr || path.empty())
    {
        state.Require(false, L"Directory size callback contract: invalid test inputs.");
        return false;
    }

    FileSystemDirectorySizeResult baseline{};
    baseline.sizeBytes       = sizeof(FileSystemDirectorySizeResult);
    const HRESULT baselineHr = dirOps->GetDirectorySize(path.c_str(), flags, nullptr, nullptr, &baseline);
    state.Require(SUCCEEDED(baselineHr) && SUCCEEDED(baseline.status),
                  std::format(L"Directory size callback contract: baseline GetDirectorySize failed. hr=0x{:08X} status=0x{:08X}",
                              static_cast<unsigned long>(baselineHr),
                              static_cast<unsigned long>(baseline.status)));
    if (FAILED(baselineHr) || FAILED(baseline.status))
    {
        return false;
    }

    const auto runCase = [&](DirectorySizeCallbackMode mode, HRESULT expectedHr, std::wstring_view label) noexcept
    {
        RecordingDirectorySizeCallback callback(mode);
        FileSystemDirectorySizeResult result{};
        result.sizeBytes = sizeof(FileSystemDirectorySizeResult);

        const HRESULT hr = dirOps->GetDirectorySize(path.c_str(), flags, &callback, nullptr, &result);
        state.Require(hr == expectedHr && result.status == expectedHr,
                      std::format(L"Directory size callback contract ({}): expected hr/status 0x{:08X}, got hr=0x{:08X} status=0x{:08X}.",
                                  label,
                                  static_cast<unsigned long>(expectedHr),
                                  static_cast<unsigned long>(hr),
                                  static_cast<unsigned long>(result.status)));
        state.Require(callback.ProgressCalls() >= 1u, std::format(L"Directory size callback contract ({}): expected at least one progress callback.", label));
        if (mode != DirectorySizeCallbackMode::FailProgress)
        {
            state.Require(callback.CancelCalls() >= 1u, std::format(L"Directory size callback contract ({}): expected at least one cancel callback.", label));
        }
    };

    runCase(DirectorySizeCallbackMode::FailProgress, kDirectorySizeProgressFailureHr, L"progress failure");
    if (! state.failure.empty())
    {
        return false;
    }

    runCase(DirectorySizeCallbackMode::FailCancel, kDirectorySizeCancelFailureHr, L"cancel failure");
    if (! state.failure.empty())
    {
        return false;
    }

    runCase(DirectorySizeCallbackMode::Cancel, HRESULT_FROM_WIN32(ERROR_CANCELLED), L"cancel");
    if (! state.failure.empty())
    {
        return false;
    }

    RecordingDirectorySizeCallback successCallback(DirectorySizeCallbackMode::Success);
    FileSystemDirectorySizeResult success{};
    success.sizeBytes       = sizeof(FileSystemDirectorySizeResult);
    const HRESULT successHr = dirOps->GetDirectorySize(path.c_str(), flags, &successCallback, nullptr, &success);
    state.Require(SUCCEEDED(successHr) && SUCCEEDED(success.status),
                  std::format(L"Directory size callback contract (success): hr=0x{:08X} status=0x{:08X}.",
                              static_cast<unsigned long>(successHr),
                              static_cast<unsigned long>(success.status)));
    state.Require(
        success.totalBytes == baseline.totalBytes,
        std::format(L"Directory size callback contract (success): totalBytes mismatch. expected={} got={}.", baseline.totalBytes, success.totalBytes));
    state.Require(success.fileCount == baseline.fileCount,
                  std::format(L"Directory size callback contract (success): fileCount mismatch. expected={} got={}.", baseline.fileCount, success.fileCount));
    state.Require(success.directoryCount == baseline.directoryCount,
                  std::format(L"Directory size callback contract (success): directoryCount mismatch. expected={} got={}.",
                              baseline.directoryCount,
                              success.directoryCount));
    state.Require(successCallback.NullPathProgressCalls() >= 1u,
                  L"Directory size callback contract (success): expected a final progress callback with currentPath=nullptr.");

    return state.failure.empty();
}

struct RecordedFileSystemItem final
{
    bool seen      = false;
    HRESULT status = S_OK;
    std::wstring sourcePath;
    std::wstring destinationPath;
};

class RecordingFileSystemCallback final : public IFileSystemCallback
{
public:
    explicit RecordingFileSystemCallback(unsigned long expectedItemCount) : _items(expectedItemCount)
    {
    }

    RecordingFileSystemCallback(const RecordingFileSystemCallback&)            = delete;
    RecordingFileSystemCallback(RecordingFileSystemCallback&&)                 = delete;
    RecordingFileSystemCallback& operator=(const RecordingFileSystemCallback&) = delete;
    RecordingFileSystemCallback& operator=(RecordingFileSystemCallback&&)      = delete;

    HRESULT STDMETHODCALLTYPE FileSystemProgress([[maybe_unused]] FileSystemOperation operationType,
                                                 [[maybe_unused]] unsigned long totalItems,
                                                 [[maybe_unused]] unsigned long completedItems,
                                                 [[maybe_unused]] uint64_t totalBytes,
                                                 [[maybe_unused]] uint64_t completedBytes,
                                                 [[maybe_unused]] const wchar_t* currentSourcePath,
                                                 [[maybe_unused]] const wchar_t* currentDestinationPath,
                                                 [[maybe_unused]] uint64_t currentItemTotalBytes,
                                                 [[maybe_unused]] uint64_t currentItemCompletedBytes,
                                                 [[maybe_unused]] FileSystemOptions* options,
                                                 [[maybe_unused]] uint64_t progressStreamId,
                                                 [[maybe_unused]] void* cookie) noexcept override
    {
        _progressCalls.fetch_add(1u, std::memory_order_relaxed);
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemItemCompleted([[maybe_unused]] FileSystemOperation operationType,
                                                      unsigned long itemIndex,
                                                      const wchar_t* sourcePath,
                                                      const wchar_t* destinationPath,
                                                      HRESULT status,
                                                      [[maybe_unused]] const FileSystemItemMutationResult* mutationResult,
                                                      [[maybe_unused]] FileSystemOptions* options,
                                                      [[maybe_unused]] void* cookie) noexcept override
    {
        {
            std::lock_guard lock(_mutex);
            if (itemIndex < _items.size())
            {
                RecordedFileSystemItem& item = _items[itemIndex];
                item.seen                    = true;
                item.status                  = status;
                item.sourcePath              = sourcePath ? sourcePath : L"";
                item.destinationPath         = destinationPath ? destinationPath : L"";
            }
        }

        _completedCalls.fetch_add(1u, std::memory_order_relaxed);
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemShouldCancel(BOOL* pCancel, [[maybe_unused]] void* cookie) noexcept override
    {
        if (pCancel == nullptr)
        {
            return E_POINTER;
        }

        *pCancel = FALSE;
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE FileSystemIssue([[maybe_unused]] FileSystemOperation operationType,
                                              [[maybe_unused]] const wchar_t* sourcePath,
                                              [[maybe_unused]] const wchar_t* destinationPath,
                                              [[maybe_unused]] HRESULT status,
                                              FileSystemIssueAction* action,
                                              IFileSystemBoundObject** expectedDestination,
                                              [[maybe_unused]] FileSystemOptions* options,
                                              [[maybe_unused]] void* cookie) noexcept override
    {
        _unexpectedIssue.store(true, std::memory_order_release);
        if (action != nullptr)
        {
            *action = FileSystemIssueAction::Cancel;
        }
        if (expectedDestination != nullptr)
        {
            *expectedDestination = nullptr;
        }
        return E_UNEXPECTED;
    }

    [[nodiscard]] bool TryGetItem(unsigned long itemIndex, RecordedFileSystemItem& outItem) const noexcept
    {
        std::lock_guard lock(_mutex);
        if (itemIndex >= _items.size() || ! _items[itemIndex].seen)
        {
            return false;
        }

        outItem = _items[itemIndex];
        return true;
    }

    [[nodiscard]] unsigned long CompletedCount() const noexcept
    {
        return _completedCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] unsigned long ProgressCount() const noexcept
    {
        return _progressCalls.load(std::memory_order_acquire);
    }

    [[nodiscard]] bool SawUnexpectedIssue() const noexcept
    {
        return _unexpectedIssue.load(std::memory_order_acquire);
    }

private:
    mutable std::mutex _mutex;
    std::vector<RecordedFileSystemItem> _items;
    std::atomic<unsigned long> _progressCalls{0};
    std::atomic<unsigned long> _completedCalls{0};
    std::atomic<bool> _unexpectedIssue{false};
};

#ifndef SYMBOLIC_LINK_FLAG_ALLOW_UNPRIVILEGED_CREATE
#define SYMBOLIC_LINK_FLAG_ALLOW_UNPRIVILEGED_CREATE 0x2u
#endif // ENABLE_TESTS

[[nodiscard]] bool TryCreateDirectorySymlink(const std::filesystem::path& linkPath, const std::filesystem::path& targetPath) noexcept
{
    std::error_code sandboxEc;
    if (! Common::Testing::RequireSandboxedLinkTarget(linkPath, targetPath, sandboxEc))
    {
        ::SetLastError(ERROR_BAD_PATHNAME); // not a skip reason: a link outside the sandbox fails the case
        return false;
    }

    const DWORD flags = SYMBOLIC_LINK_FLAG_DIRECTORY;
    // Retained fixtures must remain self-contained when their run evidence is relocated.
    const std::filesystem::path relativeTarget = targetPath.is_absolute() ? targetPath.lexically_relative(linkPath.parent_path()) : targetPath;
    if (relativeTarget.empty() || relativeTarget.is_absolute())
    {
        ::SetLastError(ERROR_BAD_PATHNAME);
        return false;
    }

    if (::CreateSymbolicLinkW(linkPath.c_str(), relativeTarget.c_str(), flags | SYMBOLIC_LINK_FLAG_ALLOW_UNPRIVILEGED_CREATE) != 0)
    {
        return true;
    }

    if (::CreateSymbolicLinkW(linkPath.c_str(), relativeTarget.c_str(), flags) != 0)
    {
        return true;
    }

    return false;
}

struct SearchJunctionReparseHeader final
{
    DWORD tag        = 0u;
    USHORT dataBytes = 0u;
    USHORT reserved  = 0u;
};
static_assert(sizeof(SearchJunctionReparseHeader) == 8u);

struct SearchJunctionMountPointHeader final
{
    USHORT substituteOffset = 0u;
    USHORT substituteLength = 0u;
    USHORT printOffset      = 0u;
    USHORT printLength      = 0u;
};
static_assert(sizeof(SearchJunctionMountPointHeader) == 8u);

[[nodiscard]] bool TryCreateDirectoryJunction(const std::filesystem::path& junctionPath, const std::filesystem::path& targetPath) noexcept
{
    std::error_code ec;
    if (! Common::Testing::RequireSandboxedLinkTarget(junctionPath, targetPath, ec))
    {
        ::SetLastError(ERROR_BAD_PATHNAME); // not a skip reason: a link outside the sandbox fails the case
        return false;
    }
    std::filesystem::remove_all(junctionPath, ec);
    ec.clear();
    std::filesystem::create_directories(junctionPath, ec);
    if (ec)
    {
        ::SetLastError(static_cast<DWORD>(ec.value()));
        return false;
    }

    const std::filesystem::path absoluteTarget = std::filesystem::absolute(targetPath, ec);
    if (ec)
    {
        ::SetLastError(static_cast<DWORD>(ec.value()));
        return false;
    }

    std::wstring printName = absoluteTarget.wstring();
    if (! printName.empty() && printName.back() != L'\\' && printName.back() != L'/')
    {
        printName.push_back(L'\\');
    }
    std::wstring substituteName = L"\\??\\";
    substituteName.append(printName);

    const size_t substituteBytes = substituteName.size() * sizeof(wchar_t);
    const size_t printBytes      = printName.size() * sizeof(wchar_t);
    const size_t pathBytes       = substituteBytes + sizeof(wchar_t) + printBytes + sizeof(wchar_t);
    const size_t payloadBytes    = sizeof(SearchJunctionMountPointHeader) + pathBytes;
    const size_t totalBytes      = sizeof(SearchJunctionReparseHeader) + payloadBytes;
    if (payloadBytes > static_cast<size_t>((std::numeric_limits<USHORT>::max)()) || totalBytes > MAXIMUM_REPARSE_DATA_BUFFER_SIZE)
    {
        ::SetLastError(ERROR_BUFFER_OVERFLOW);
        return false;
    }

    std::vector<std::byte> buffer(totalBytes);
    auto* header      = reinterpret_cast<SearchJunctionReparseHeader*>(buffer.data());
    header->tag       = IO_REPARSE_TAG_MOUNT_POINT;
    header->dataBytes = static_cast<USHORT>(payloadBytes);

    auto* mountHeader             = reinterpret_cast<SearchJunctionMountPointHeader*>(buffer.data() + sizeof(SearchJunctionReparseHeader));
    mountHeader->substituteLength = static_cast<USHORT>(substituteBytes);
    mountHeader->printOffset      = static_cast<USHORT>(substituteBytes + sizeof(wchar_t));
    mountHeader->printLength      = static_cast<USHORT>(printBytes);

    std::byte* pathBuffer = buffer.data() + sizeof(SearchJunctionReparseHeader) + sizeof(SearchJunctionMountPointHeader);
    std::memcpy(pathBuffer, substituteName.data(), substituteBytes);
    std::memcpy(pathBuffer + substituteBytes + sizeof(wchar_t), printName.data(), printBytes);

    wil::unique_handle junctionHandle(
        ::CreateFileW(junctionPath.c_str(), GENERIC_WRITE, 0u, nullptr, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS, nullptr));
    if (! junctionHandle)
    {
        return false;
    }

    DWORD bytesReturned = 0u;
    return ::DeviceIoControl(
               junctionHandle.get(), FSCTL_SET_REPARSE_POINT, buffer.data(), static_cast<DWORD>(buffer.size()), nullptr, 0u, &bytesReturned, nullptr) != 0;
}

[[nodiscard]] bool WriteFileFill(const std::filesystem::path& path, char ch, size_t sizeBytes) noexcept
{
    if (sizeBytes == 0)
    {
        return SelfTest::WriteBinaryFile(path, {});
    }

    const std::string text(sizeBytes, ch);
    const std::span<const char> textBytes(text.data(), text.size());
    return SelfTest::WriteBinaryFile(path, std::as_bytes(textBytes));
}

struct CaseFolders
{
    std::filesystem::path left;
    std::filesystem::path right;
};

void ClearAttributesForRemoval(const std::filesystem::path& path) noexcept
{
    if (path.empty())
    {
        return;
    }

    const DWORD attrs = GetFileAttributesW(path.c_str());
    if (attrs == INVALID_FILE_ATTRIBUTES)
    {
        return;
    }

    const DWORD writableAttrs = attrs & ~(FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM);
    static_cast<void>(SetFileAttributesW(path.c_str(), writableAttrs == 0 ? FILE_ATTRIBUTE_NORMAL : writableAttrs));
}

void ClearTreeAttributesForRemoval(const std::filesystem::path& root) noexcept
{
    std::error_code ec;
    if (! std::filesystem::exists(root, ec))
    {
        return;
    }

    std::vector<std::filesystem::path> paths;
    for (std::filesystem::recursive_directory_iterator it(root, std::filesystem::directory_options::skip_permission_denied, ec), end; it != end;)
    {
        paths.push_back(it->path());
        it.increment(ec);
        if (ec)
        {
            ec.clear();
        }
    }

    for (auto it = paths.rbegin(); it != paths.rend(); ++it)
    {
        ClearAttributesForRemoval(*it);
    }

    ClearAttributesForRemoval(root);
}

[[nodiscard]] bool RemoveCaseRootForSetup(const std::filesystem::path& caseRoot) noexcept
{
    std::error_code ec;
    if (! std::filesystem::exists(caseRoot, ec))
    {
        return true;
    }

    std::filesystem::remove_all(caseRoot, ec);
    if (! ec && ! std::filesystem::exists(caseRoot, ec))
    {
        return true;
    }

    ClearTreeAttributesForRemoval(caseRoot);
    ec.clear();
    std::filesystem::remove_all(caseRoot, ec);
    return ! ec && ! std::filesystem::exists(caseRoot, ec);
}

[[nodiscard]] std::optional<CaseFolders> CreateCaseFolders(const std::filesystem::path& base, std::wstring_view caseName) noexcept
{
    std::filesystem::path caseRoot = base / std::filesystem::path(caseName);
    std::filesystem::path left     = caseRoot / L"left";
    std::filesystem::path right    = caseRoot / L"right";

    if (! RemoveCaseRootForSetup(caseRoot))
    {
        return std::nullopt;
    }

    SelfTest::EnsureDirectory(left);
    SelfTest::EnsureDirectory(right);
    if (! SelfTest::PathExists(left) || ! SelfTest::PathExists(right))
    {
        return std::nullopt;
    }

    return CaseFolders{std::move(left), std::move(right)};
}

void AppendCompareSelfTestTraceLine(std::wstring_view message) noexcept
{
    Trace(message);
}

[[nodiscard]] std::vector<std::wstring> EnumerateDirectoryNames(const wil::com_ptr<IFileSystem>& fs,
                                                                const std::filesystem::path& folder,
                                                                SelfTest::CaseState& state) noexcept
{
    if (! fs)
    {
        state.Require(false, L"EnumerateDirectoryNames: file system is null.");
        return {};
    }

    wil::com_ptr<IFilesInformation> info;
    const HRESULT hr = fs->ReadDirectoryInfo(folder.c_str(), info.put());
    state.Require(SUCCEEDED(hr), L"EnumerateDirectoryNames: ReadDirectoryInfo failed.");
    if (FAILED(hr) || ! info)
    {
        return {};
    }

    FileInfo* head         = nullptr;
    const HRESULT hrBuffer = info->GetBuffer(&head);
    state.Require(SUCCEEDED(hrBuffer), L"EnumerateDirectoryNames: GetBuffer failed.");
    if (FAILED(hrBuffer) || head == nullptr)
    {
        return {};
    }

    std::vector<std::wstring> result;
    for (FileInfo* entry = head; entry != nullptr;)
    {
        const size_t nameChars = static_cast<size_t>(entry->FileNameSize) / sizeof(wchar_t);
        result.emplace_back(entry->FileName, nameChars);

        if (entry->NextEntryOffset == 0)
        {
            break;
        }
        entry = reinterpret_cast<FileInfo*>(reinterpret_cast<unsigned char*>(entry) + entry->NextEntryOffset);
    }

    return result;
}

[[nodiscard]] bool ContainsName(const std::vector<std::wstring>& names, std::wstring_view name) noexcept
{
    return std::any_of(names.begin(), names.end(), [&](const std::wstring& value) noexcept { return value == name; });
}

struct DirectoryEntrySnapshot
{
    std::wstring name;
    unsigned long attributes = 0;
    uint64_t sizeBytes       = 0;
};

[[nodiscard]] std::vector<DirectoryEntrySnapshot> SnapshotDirectoryEntries(const wil::com_ptr<IFileSystem>& fs,
                                                                           const wchar_t* path,
                                                                           SelfTest::CaseState& state,
                                                                           std::wstring_view label) noexcept
{
    if (! fs || path == nullptr)
    {
        state.Require(false, std::format(L"{}: invalid directory snapshot inputs.", label));
        return {};
    }

    wil::com_ptr<IFilesInformation> info;
    const HRESULT readHr = fs->ReadDirectoryInfo(path, info.put());
    state.Require(SUCCEEDED(readHr) && info, std::format(L"{}: ReadDirectoryInfo('{}') failed. hr=0x{:08X}", label, path, static_cast<unsigned long>(readHr)));
    if (FAILED(readHr) || ! info)
    {
        return {};
    }

    FileInfo* head         = nullptr;
    const HRESULT bufferHr = info->GetBuffer(&head);
    state.Require(SUCCEEDED(bufferHr), std::format(L"{}: GetBuffer failed. hr=0x{:08X}", label, static_cast<unsigned long>(bufferHr)));
    if (FAILED(bufferHr) || head == nullptr)
    {
        return {};
    }

    std::vector<DirectoryEntrySnapshot> entries;
    for (FileInfo* entry = head; entry != nullptr;)
    {
        const size_t nameChars = static_cast<size_t>(entry->FileNameSize) / sizeof(wchar_t);
        entries.push_back(DirectoryEntrySnapshot{
            .name       = std::wstring(entry->FileName, nameChars),
            .attributes = entry->FileAttributes,
            .sizeBytes  = entry->EndOfFile < 0 ? 0u : static_cast<uint64_t>(entry->EndOfFile),
        });

        if (entry->NextEntryOffset == 0)
        {
            break;
        }
        entry = reinterpret_cast<FileInfo*>(reinterpret_cast<unsigned char*>(entry) + entry->NextEntryOffset);
    }

    return entries;
}

[[nodiscard]] const DirectoryEntrySnapshot* FindDirectoryEntrySnapshot(const std::vector<DirectoryEntrySnapshot>& entries, std::wstring_view name) noexcept
{
    const auto it = std::find_if(entries.begin(), entries.end(), [&](const DirectoryEntrySnapshot& entry) noexcept { return entry.name == name; });
    return it == entries.end() ? nullptr : &(*it);
}

[[nodiscard]] bool ReadPluginFileText(
    IFileSystemIO* io, const wchar_t* path, std::string& outText, SelfTest::CaseState& state, std::wstring_view label) noexcept
{
    outText.clear();
    if (io == nullptr || path == nullptr)
    {
        state.Require(false, std::format(L"{}: invalid read inputs.", label));
        return false;
    }

    wil::com_ptr<IFileReader> reader;
    const HRESULT createHr = io->CreateFileReader(path, reader.put());
    state.Require(SUCCEEDED(createHr) && reader,
                  std::format(L"{}: CreateFileReader('{}') failed. hr=0x{:08X}", label, path, static_cast<unsigned long>(createHr)));
    if (FAILED(createHr) || ! reader)
    {
        return false;
    }

    uint64_t sizeBytes   = 0;
    const HRESULT sizeHr = reader->GetSize(&sizeBytes);
    state.Require(SUCCEEDED(sizeHr), std::format(L"{}: GetSize failed. hr=0x{:08X}", label, static_cast<unsigned long>(sizeHr)));
    state.Require(sizeBytes <= static_cast<uint64_t>((std::numeric_limits<size_t>::max)()), std::format(L"{}: file too large for selftest.", label));
    if (FAILED(sizeHr) || sizeBytes > static_cast<uint64_t>((std::numeric_limits<size_t>::max)()))
    {
        return false;
    }

    outText.assign(static_cast<size_t>(sizeBytes), '\0');
    size_t totalRead = 0;
    while (totalRead < outText.size())
    {
        const size_t remaining           = outText.size() - totalRead;
        const unsigned long requestBytes = static_cast<unsigned long>((std::min)(remaining, static_cast<size_t>((std::numeric_limits<unsigned long>::max)())));
        unsigned long chunkRead          = 0;
        const HRESULT readHr             = reader->Read(outText.data() + totalRead, requestBytes, &chunkRead);
        state.Require(SUCCEEDED(readHr), std::format(L"{}: Read failed after {} bytes. hr=0x{:08X}", label, totalRead, static_cast<unsigned long>(readHr)));
        if (FAILED(readHr))
        {
            return false;
        }
        if (chunkRead == 0)
        {
            break;
        }
        totalRead += chunkRead;
    }

    state.Require(totalRead == outText.size(), std::format(L"{}: expected {} bytes, read {}.", label, outText.size(), totalRead));
    outText.resize(totalRead);
    return state.failure.empty();
}

[[nodiscard]] bool WritePluginFileText(
    IFileSystemIO* io, const wchar_t* path, FileSystemFlags flags, std::string_view text, SelfTest::CaseState& state, std::wstring_view label) noexcept
{
    if (io == nullptr || path == nullptr)
    {
        state.Require(false, std::format(L"{}: invalid write inputs.", label));
        return false;
    }
    if (text.size() > static_cast<size_t>((std::numeric_limits<unsigned long>::max)()))
    {
        state.Require(false, std::format(L"{}: payload is too large for one selftest write.", label));
        return false;
    }

    wil::com_ptr<IFileWriter> writer;
    const HRESULT createHr = io->CreateFileWriter(path, flags, writer.put());
    state.Require(SUCCEEDED(createHr) && writer,
                  std::format(L"{}: CreateFileWriter('{}') failed. hr=0x{:08X}", label, path, static_cast<unsigned long>(createHr)));
    if (FAILED(createHr) || ! writer)
    {
        return false;
    }

    uint64_t position          = 0;
    const HRESULT initialPosHr = writer->GetPosition(&position);
    state.Require(SUCCEEDED(initialPosHr) && position == 0u,
                  std::format(L"{}: initial writer position expected 0, got {} hr=0x{:08X}.", label, position, static_cast<unsigned long>(initialPosHr)));

    const unsigned long expectedBytes = static_cast<unsigned long>(text.size());
    unsigned long written             = 0;
    const HRESULT writeHr             = writer->Write(text.data(), expectedBytes, &written);
    state.Require(SUCCEEDED(writeHr) && written == expectedBytes,
                  std::format(L"{}: Write expected {} bytes, wrote {} hr=0x{:08X}.", label, text.size(), written, static_cast<unsigned long>(writeHr)));
    if (FAILED(writeHr) || written != expectedBytes)
    {
        return false;
    }

    const uint64_t expectedPosition = static_cast<uint64_t>(text.size());
    const HRESULT positionHr        = writer->GetPosition(&position);
    state.Require(
        SUCCEEDED(positionHr) && position == expectedPosition,
        std::format(L"{}: writer position expected {}, got {} hr=0x{:08X}.", label, expectedPosition, position, static_cast<unsigned long>(positionHr)));

    const HRESULT commitHr = writer->Commit();
    state.Require(SUCCEEDED(commitHr), std::format(L"{}: Commit failed. hr=0x{:08X}", label, static_cast<unsigned long>(commitHr)));
    return SUCCEEDED(commitHr) && state.failure.empty();
}

template <typename TInterface>
void RequireMtpSupportedQiIdentity(IFileSystem* fs, IUnknown* canonicalUnknown, SelfTest::CaseState& state, std::wstring_view label) noexcept
{
    if (fs == nullptr || canonicalUnknown == nullptr)
    {
        state.Require(false, std::format(L"MTP QI: invalid inputs for {}.", label));
        return;
    }

    wil::com_ptr<TInterface> iface;
    const HRESULT qiHr = fs->QueryInterface(__uuidof(TInterface), iface.put_void());
    state.Require(SUCCEEDED(qiHr) && iface, std::format(L"MTP QI: {} failed. hr=0x{:08X}", label, static_cast<unsigned long>(qiHr)));
    if (FAILED(qiHr) || ! iface)
    {
        return;
    }

    wil::com_ptr<IUnknown> identity;
    const HRESULT identityHr = iface->QueryInterface(__uuidof(IUnknown), identity.put_void());
    state.Require(SUCCEEDED(identityHr) && identity,
                  std::format(L"MTP QI: {} did not QI back to IUnknown. hr=0x{:08X}", label, static_cast<unsigned long>(identityHr)));
    state.Require(identity.get() == canonicalUnknown, std::format(L"MTP QI: {} returned a different COM identity.", label));
}

void RequireMtpUnsupportedQi(IFileSystem* fs, REFIID riid, SelfTest::CaseState& state, std::wstring_view label) noexcept
{
    if (fs == nullptr)
    {
        state.Require(false, std::format(L"MTP QI: invalid unsupported-QI input for {}.", label));
        return;
    }

    void* raw          = reinterpret_cast<void*>(static_cast<uintptr_t>(1u));
    const HRESULT qiHr = fs->QueryInterface(riid, &raw);
    state.Require(qiHr == E_NOINTERFACE && raw == nullptr,
                  std::format(L"MTP QI: {} expected E_NOINTERFACE/null, got hr=0x{:08X} ptr=0x{:016X}.",
                              label,
                              static_cast<unsigned long>(qiHr),
                              reinterpret_cast<uintptr_t>(raw)));
    if (SUCCEEDED(qiHr) && raw != nullptr)
    {
        reinterpret_cast<IUnknown*>(raw)->Release();
    }
}

struct GetDecisionSehContext
{
    CompareDirectoriesSession* session                                   = nullptr;
    std::shared_ptr<const CompareDirectoriesFolderDecision>* outDecision = nullptr;
};

void InvokeGetRootDecision(void* rawContext) noexcept
{
    auto* ctx = static_cast<GetDecisionSehContext*>(rawContext);
    if (! ctx || ! ctx->session || ! ctx->outDecision)
    {
        return;
    }

    *ctx->outDecision = ctx->session->GetOrComputeDecision(std::filesystem::path{});
}

[[nodiscard]] bool TryGetRootDecisionWithSeh(CompareDirectoriesSession& session, std::shared_ptr<const CompareDirectoriesFolderDecision>& outDecision) noexcept
{
    GetDecisionSehContext ctx{};
    ctx.session     = &session;
    ctx.outDecision = &outDecision;

    __try
    {
        InvokeGetRootDecision(&ctx);
        return true;
    }
    __except (CrashHandler::WriteDumpForException(GetExceptionInformation()))
    {
        return false;
    }
}

[[nodiscard]] std::shared_ptr<const CompareDirectoriesFolderDecision> ComputeRootDecision(wil::com_ptr<IFileSystem> baseFs,
                                                                                          const CaseFolders& folders,
                                                                                          Common::Settings::CompareDirectoriesSettings settings,
                                                                                          SelfTest::CaseState& state) noexcept
{
    if (! baseFs)
    {
        state.Require(false, L"Base file system is null.");
        return {};
    }

    auto session = std::make_shared<CompareDirectoriesSession>(baseFs, baseFs, folders.left, folders.right, std::move(settings));
    std::shared_ptr<const CompareDirectoriesFolderDecision> decision;
    if (! TryGetRootDecisionWithSeh(*session, decision))
    {
        state.Require(false, L"GetOrComputeDecision crashed.");
        return {};
    }
    state.Require(static_cast<bool>(decision), L"GetOrComputeDecision returned null.");
    if (! decision)
    {
        return {};
    }

    state.Require(SUCCEEDED(decision->hr), L"Decision hr is failure.");
    return decision;
}

[[nodiscard]] bool StartScanAndWaitForIdle(const std::shared_ptr<CompareDirectoriesSession>& session, std::chrono::milliseconds timeout) noexcept
{
    if (! session)
    {
        return false;
    }

    std::mutex mutex;
    std::condition_variable cv;
    bool started = false;
    bool done    = false;

    session->SetScanProgressCallback([&](const std::filesystem::path&, std::wstring_view, uint64_t, uint64_t, uint32_t activeScans, uint64_t, uint64_t) noexcept
    {
        std::lock_guard lock(mutex);
        if (activeScans != 0u)
        {
            started = true;
        }
        if (started && activeScans == 0u)
        {
            done = true;
            cv.notify_all();
        }
    });

    session->StartScan();

    {
        std::unique_lock lock(mutex);
        static_cast<void>(cv.wait_for(lock, timeout, [&] { return done; }));
    }

    session->SetScanProgressCallback({});
    return done;
}

[[nodiscard]] bool DrainPendingSubdirUpdates(const std::shared_ptr<CompareDirectoriesSession>& session, size_t maxIterations) noexcept
{
    if (! session)
    {
        return false;
    }

    for (size_t i = 0; i < maxIterations; ++i)
    {
        if (! session->FlushPendingSubdirUpdatesBudgeted(64))
        {
            return true;
        }
        std::this_thread::sleep_for(std::chrono::milliseconds(1));
    }

    return false;
}

[[nodiscard]] bool DrainPendingSubdirUpdatesUntilQuiet(const std::shared_ptr<CompareDirectoriesSession>& session, std::chrono::milliseconds timeout) noexcept
{
    using namespace std::chrono_literals;

    if (! session)
    {
        return false;
    }

    const auto deadline = std::chrono::steady_clock::now() + timeout;
    size_t emptySamples = 0u;
    while (std::chrono::steady_clock::now() < deadline)
    {
        const bool morePending                  = session->FlushPendingSubdirUpdatesBudgeted(64);
        const CompareDirectoriesPerfStats stats = session->GetPerfStats();
        if (! morePending && stats.pendingSubdirUpdates == 0u)
        {
            ++emptySamples;
            if (emptySamples >= 2u)
            {
                return true;
            }
        }
        else
        {
            emptySamples = 0u;
        }

        std::this_thread::sleep_for(1ms);
    }

    return false;
}

[[nodiscard]] const CompareDirectoriesItemDecision* FindItem(const CompareDirectoriesFolderDecision& decision, std::wstring_view name) noexcept
{
    const auto it = decision.items.find(name);
    if (it == decision.items.end())
    {
        return nullptr;
    }
    return &it->second;
}

[[nodiscard]] std::shared_ptr<const CompareDirectoriesFolderDecision> WaitForContentCompare(const std::shared_ptr<CompareDirectoriesSession>& session,
                                                                                            const std::filesystem::path& relativeFolder,
                                                                                            std::wstring_view itemName,
                                                                                            SelfTest::CaseState& state) noexcept
{
    if (! session)
    {
        state.Require(false, L"WaitForContentCompare: session is null.");
        return {};
    }

    const auto deadline =
        std::chrono::steady_clock::now() + std::chrono::milliseconds{static_cast<std::chrono::milliseconds::rep>(SelfTest::ScaleTimeout(5000))};
    while (std::chrono::steady_clock::now() < deadline)
    {
        auto decision = session->GetOrComputeDecision(relativeFolder);
        state.Require(static_cast<bool>(decision), L"WaitForContentCompare: decision is null.");
        if (! decision)
        {
            return {};
        }

        const auto* item = FindItem(*decision, itemName);
        // In differences-only mode, pending content placeholders may be elided to keep memory bounded.
        // Allow the item to appear later once content compare determines it is actually different.
        if (! item)
        {
            std::this_thread::sleep_for(std::chrono::milliseconds(10));
            continue;
        }

        if (! HasFlag(item->differenceMask, CompareDirectoriesDiffBit::ContentPending))
        {
            return decision;
        }

        std::this_thread::sleep_for(std::chrono::milliseconds(10));
    }

    state.Require(false, std::format(L"Timed out waiting for content compare: {}.", itemName));
    return session->GetOrComputeDecision(relativeFolder);
}
} // namespace

std::vector<std::wstring> CompareDirectoriesSelfTest::ListCases(const SelfTest::SelfTestOptions& options) noexcept
{
    std::vector<std::wstring> names;
    names.reserve(std::size(kCompareCaseNames));
    for (const std::wstring_view name : kCompareCaseNames)
    {
        if (SelfTest::CaseFilterMatches(options.caseFilter, name))
        {
            names.emplace_back(name);
        }
    }
    return names;
}

bool CompareDirectoriesSelfTest::RequiresHostServices(const SelfTest::SelfTestOptions& options) noexcept
{
    // Compare's Connection Manager and credential cases need the existing UI-thread
    // host even when no prompt is permitted. Keep pure engine and UNC-only cases
    // headless; this startup policy never grants access or weakens host validation.
    for (const std::wstring_view name : kCompareCaseNames)
    {
        const bool needsHost = (name.starts_with(L"remote_") && name != L"remote_file_smb") || name == L"host_fallback_search_remote_ftp_name_only" ||
                               name == L"host_services_startup_context" || name == L"windows_hello_cache" || name == L"oauth_refresh_token_storage" ||
                               name == L"google_drive_cleared_client_id_requires_configuration" || name == L"google_drive_connection_requires_refresh_token" ||
                               name == L"onedrive_personal_cleared_client_id_requires_configuration";
        if (needsHost && SelfTest::CaseFilterMatches(options.caseFilter, name))
        {
            return true;
        }
    }
    return false;
}

bool CompareDirectoriesSelfTest::Run(const SelfTest::SelfTestOptions& options, SelfTest::SelfTestSuiteResult* outResult) noexcept
{
    const auto startedAt = std::chrono::steady_clock::now();
    Debug::Info(L"CompareSelfTest: begin");
    AppendCompareSelfTestTraceLine(L"Run: begin");

    SelfTest::SelfTestSuiteResult suite{};
    suite.suite = SelfTest::SelfTestSuite::CompareDirectories;

    std::wstring fatalSetupFailure;

    wil::com_ptr<IFileSystem> baseFs = GetLocalFileSystem();
    if (! baseFs)
    {
        fatalSetupFailure = L"CompareSelfTest: local file system plugin not available.";
    }

    const std::filesystem::path suiteRoot = SelfTest::GetTempRoot(SelfTest::SelfTestSuite::CompareDirectories);
    if (fatalSetupFailure.empty() && suiteRoot.empty())
    {
        fatalSetupFailure = L"CompareSelfTest: suite artifact root not available.";
    }

    const std::filesystem::path root = suiteRoot / L"work";
    if (fatalSetupFailure.empty() && ! SelfTest::EnsureDirectory(root))
    {
        fatalSetupFailure = L"CompareSelfTest: failed to create work root folder.";
    }

    if (! fatalSetupFailure.empty())
    {
        AppendCompareSelfTestTraceLine(L"Run: aborting due to setup failure");
        AppendCaseResult(suite, L"setup", SelfTest::SelfTestCaseResult::Status::failed, fatalSetupFailure);
        AppendSkippedCompareCasesForSetupFailure(options, suite, std::format(L"not executed due to suite setup failure: {}", fatalSetupFailure));
    }
    else
    {
        AppendCompareSelfTestTraceLine(L"Run: root created");
    }

    std::wstring guid = MakeGuidText();
    if (guid.empty())
    {
        guid = L"0";
    }

    wil::com_ptr<IFileSystem> dummyFs = GetDummyFileSystem();
    wil::com_ptr<IInformations> dummyInfo;
    wil::com_ptr<IFileSystemIO> dummyIo;
    wil::com_ptr<IFileSystemDirectoryOperations> dummyOps;

    const auto initializeDummyFileSystem = [&]() noexcept -> std::wstring
    {
        std::wstring setupFailure;
        if (! dummyFs)
        {
            setupFailure = L"CompareSelfTest: FileSystemDummy plugin not available.";
        }
        else
        {
            AppendCompareSelfTestTraceLine(L"Run: dummy plugin setup");
            if (! CreateInformations(dummyFs, dummyInfo))
            {
                setupFailure = L"CompareSelfTest: FileSystemDummy missing IInformations.";
            }
            else
            {
                const HRESULT setHr =
                    dummyInfo->SetConfiguration("{\"maxChildrenPerDirectory\":0,\"maxDepth\":0,\"seed\":1,\"latencyMs\":0,\"virtualSpeedLimit\":\"0\"}");
                if (FAILED(setHr))
                {
                    setupFailure = L"CompareSelfTest: FileSystemDummy SetConfiguration failed.";
                }
            }

            if (setupFailure.empty() && ! CreateFileSystemIo(dummyFs, dummyIo))
            {
                setupFailure = L"CompareSelfTest: FileSystemDummy missing IFileSystemIO.";
            }
            if (setupFailure.empty() && ! CreateFileSystemDirectoryOperations(dummyFs, dummyOps))
            {
                setupFailure = L"CompareSelfTest: FileSystemDummy missing IFileSystemDirectoryOperations.";
            }
        }

        return setupFailure;
    };

    const auto resetSharedPluginInterfaces = [&]() noexcept
    {
        dummyOps.reset();
        dummyIo.reset();
        dummyInfo.reset();
        dummyFs.reset();
        baseFs.reset();
    };

    const auto reacquireSharedPluginInterfaces = [&]() noexcept
    {
        baseFs  = GetLocalFileSystem();
        dummyFs = GetDummyFileSystem();
        dummyInfo.reset();
        dummyIo.reset();
        dummyOps.reset();
        static_cast<void>(initializeDummyFileSystem());
    };

    if (fatalSetupFailure.empty())
    {
        const std::wstring setupFailure = initializeDummyFileSystem();
        if (! setupFailure.empty())
        {
            AppendCaseResult(suite, L"setup", SelfTest::SelfTestCaseResult::Status::failed, setupFailure);
        }
    }

    if (fatalSetupFailure.empty())
    {
#include "CompareDirectoriesEngine.Tests.Cases.CoreDiffs.cpp"
#include "CompareDirectoriesEngine.Tests.Cases.RuntimeAndRemote.cpp"
        // MTP runtime-refresh coverage intentionally unloads/reloads file-system
        // plugin modules. Release manager-owned plugin interfaces before that
        // block so COM destructors cannot run after FreeLibrary.
        resetSharedPluginInterfaces();
#include "CompareDirectoriesEngine.Tests.Cases.Mtp.cpp"
        reacquireSharedPluginInterfaces();
#include "CompareDirectoriesEngine.Tests.Cases.SearchAndIndex.cpp"

        // Every case drains its own work before it returns; purge whatever a Recycle journaled after
        // the last case boundary so no recycled test item outlives the suite.
        if (! options.listCasesOnly)
        {
            SelfTest::PurgeRecycledTestItemsAtSuiteEnd(suite);
        }

        AppendCompareSelfTestTraceLine(L"Run: finalizing");

        const auto endedAt = std::chrono::steady_clock::now();
        suite.durationMs   = static_cast<uint64_t>(std::chrono::duration_cast<std::chrono::milliseconds>(endedAt - startedAt).count());

        if (outResult)
        {
            *outResult = suite;
        }

        if (options.writeJsonSummary)
        {
            const std::filesystem::path jsonPath = SelfTest::GetSuiteArtifactPath(SelfTest::SelfTestSuite::CompareDirectories, L"results.json");
            SelfTest::WriteSuiteJson(suite, jsonPath);
        }

        if (suite.failed != 0)
        {
            AppendCompareSelfTestTraceLine(L"Run: failed");
            Debug::Error(L"CompareSelfTest: failed.");
            return false;
        }

        AppendCompareSelfTestTraceLine(L"Run: passed");
        Debug::Info(L"CompareSelfTest: passed.");
        return true;
    }

#endif
