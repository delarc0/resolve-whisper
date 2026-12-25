"""Drive the render queue, including the first poll and the failure exits."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, call, patch

import resolve_api


class TestRenderAudio(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = folder.name
        self.audio = Path(self.folder, "Sample_audio.wav")
        self.timeline = Mock()
        self.timeline.GetName.return_value = "Sample"
        self.project = project = Mock()
        project.GetRenderPresetList.return_value = ["Audio Only", "Master"]
        project.IsRenderingInProgress.return_value = False
        project.GetCurrentRenderFormatAndCodec.return_value = {"format": "mov", "codec": "h264"}
        project.GetCurrentRenderMode.return_value = 1
        project.AddRenderJob.side_effect = ["probe", "caption"]
        self.job = {"JobId": "caption", "TargetDir": self.folder,
                    "OutputFilename": self.audio.name, "IsExportVideo": False,
                    "IsExportAudio": True, "SelectAllFrames": True}
        def jobs():
            queue = [{"JobId": "user"}]
            if project.AddRenderJob.call_count == 1:
                queue.append({"JobId": "probe", "TargetDir": self.folder, "CustomName": "Original"})
            if project.AddRenderJob.call_count == 2:
                queue.append(self.job)
            return queue

        project.GetRenderJobList.side_effect = jobs
        project.GetRenderJobStatus.side_effect = [
            {"JobStatus": "Rendering", "CompletionPercentage": 30},
            {"JobStatus": "Complete", "CompletionPercentage": 100},
        ]
        self.status = Mock()

    def render(self):
        with patch.object(resolve_api, "get_resolve", return_value=None), \
                patch("resolve_api.time.sleep"):
            return resolve_api.render_audio(self.project, self.timeline, self.folder,
                                            fps=25, on_status=self.status)

    def assert_restored(self):
        self.project.SetCurrentRenderFormatAndCodec.assert_called_with("mov", "h264")
        self.project.SetCurrentRenderMode.assert_called_with(1)
        self.project.SetRenderSettings.assert_called_with(
            {"TargetDir": self.folder, "CustomName": "Original"})
        self.assertNotIn(call("user"), self.project.DeleteRenderJob.call_args_list)

    def test_polls_until_complete_and_returns_rendered_file(self):
        self.audio.touch()
        self.assertEqual(self.render(), (str(self.audio), 0.0))
        self.assertEqual(self.status.call_args_list, [
            call("rendering_audio", "30% complete", progress=30),
            call("rendering_audio", "100% complete", progress=100),
        ])
        self.assertEqual(self.project.DeleteRenderJob.call_args_list, [call("probe"), call("caption")])
        self.assert_restored()

    def test_rejected_output_never_renders_to_user_folder(self):
        self.project.SetRenderSettings.side_effect = [False, True]
        self.assertEqual(self.render(), (None, 0.0))
        self.project.StartRendering.assert_not_called()
        self.assert_restored()

    def test_missing_job_never_starts(self):
        self.job["JobId"] = "other"
        self.assertEqual(self.render(), (None, 0.0))
        self.project.StartRendering.assert_not_called()
        self.assert_restored()

    def test_wrong_destination_never_starts(self):
        self.job["TargetDir"] = str(Path(self.folder).parent)
        self.assertEqual(self.render(), (None, 0.0))
        self.project.StartRendering.assert_not_called()
        self.assert_restored()

    def test_an_active_render_is_left_alone(self):
        self.project.IsRenderingInProgress.return_value = True
        self.assertEqual(self.render(), (None, 0.0))
        self.project.AddRenderJob.assert_not_called()
        self.project.StopRendering.assert_not_called()
        self.project.LoadRenderPreset.assert_not_called()

    def test_cancel_during_setup_restores_deliver(self):
        self.project.AddRenderJob.side_effect = ["probe", KeyboardInterrupt()]
        with self.assertRaises(KeyboardInterrupt):
            self.render()
        self.project.StopRendering.assert_not_called()
        self.project.DeleteRenderJob.assert_called_with("caption")
        self.assert_restored()

    def test_callback_failure_stops_only_a_still_active_caption_render(self):
        self.status.side_effect = ValueError("callback failed")
        self.project.GetRenderJobStatus.side_effect = [{"JobStatus": "Rendering"}] * 2
        with self.assertRaises(ValueError):
            self.render()
        self.project.StopRendering.assert_called_once()
        self.assert_restored()

    def test_cancel_after_completion_leaves_other_renders_alone(self):
        self.status.side_effect = KeyboardInterrupt
        with self.assertRaises(KeyboardInterrupt):
            self.render()
        self.project.StopRendering.assert_not_called()
        self.assert_restored()

    def test_connection_lost_reports_error_and_cleans_up(self):
        self.project.GetRenderJobStatus.side_effect = [None] * 20
        self.project.GetName.return_value = None
        self.assertEqual(self.render(), (None, 0.0))
        self.status.assert_called_with("error", "Lost connection to Resolve.")
        self.assert_restored()

    def test_windows_cancel_restores_the_job_instead_of_terminating_python(self):
        import caption
        status_file = str(Path(self.folder) / "status.json")
        Path(status_file + ".cancel").touch()
        self.status.side_effect = caption._write_status
        self.project.GetRenderJobStatus.side_effect = None
        self.project.GetRenderJobStatus.return_value = {"JobStatus": "Rendering"}
        with patch.object(caption, "STATUS_FILE", status_file), patch("sys.platform", "win32"):
            with self.assertRaises(KeyboardInterrupt):
                self.render()
        self.project.StopRendering.assert_called_once()
        self.assert_restored()
        self.assertFalse(Path(status_file + ".cancel").exists())

    def test_failed_or_cancelled_job_restores_the_queue(self):
        self.project.GetRenderJobStatus.side_effect = [{"JobStatus": "Cancelled"}]
        self.assertEqual(self.render(), (None, 0.0))
        self.assert_restored()
        self.project.DeleteRenderJob.assert_called_with("caption")

    def test_settings_are_restored_even_on_partial_preset_load(self):
        self.project.LoadRenderPreset.return_value = False
        self.assertEqual(self.render(), (None, 0.0))
        self.assert_restored()
        self.project.StartRendering.assert_not_called()

    def test_probe_restores_video_audio_and_dimensions(self):
        self.project.GetRenderJobList.side_effect = [
            [], [{"JobId": "probe", "TargetDir": self.folder, "OutputFilename": "Original.mov",
                  "PresetName": "Master", "IsExportVideo": True, "IsExportAudio": False,
                  "FormatWidth": 1080, "FormatHeight": 1350, "FrameRate": "23.976",
                  "AudioBitDepth": "24", "AudioSampleRate": 48000, "MarkIn": 100}],
            [self.job], [self.job],
        ]
        self.audio.touch()
        self.render()
        for key, value in {
            "ExportVideo": True, "ExportAudio": False, "FormatWidth": 1080,
            "FormatHeight": 1350, "FrameRate": 23.976, "AudioBitDepth": 24,
            "AudioSampleRate": 48000,
        }.items():
            self.project.SetRenderSettings.assert_any_call({key: value})
        self.project.LoadRenderPreset.assert_called_with("Master")
        self.assert_restored()


class TestPlacement(unittest.TestCase):
    def setUp(self):
        self.project = Mock()
        self.timeline = self.project.GetCurrentTimeline.return_value
        self.timeline.GetUniqueId.return_value = "first"
        self.timeline.GetTrackCount.return_value = 1
        self.pool = Mock()

    def place(self):
        from caption import _place_subtitles
        return _place_subtitles(self.project, self.timeline, self.pool, ["new"])

    def test_empty_track_is_reused_and_append_is_verified(self):
        self.timeline.GetItemListInTrack.side_effect = [[], ["item"]]
        self.pool.AppendToTimeline.return_value = None
        self.assertTrue(self.place())
        self.pool.AppendToTimeline.assert_called_once_with(["new"])
        self.timeline.AddTrack.assert_not_called()

    def test_new_track_only_if_none_exist(self):
        self.timeline.GetTrackCount.side_effect = [0, 1]
        self.timeline.GetItemListInTrack.return_value = ["item"]
        self.assertTrue(self.place())
        self.timeline.AddTrack.assert_called_once_with("subtitle")

    def test_subtitles_on_second_track_are_not_overlaid(self):
        self.timeline.GetTrackCount.return_value = 2
        self.timeline.GetItemListInTrack.side_effect = [[], ["hand-edited"]]
        self.assertFalse(self.place())
        self.pool.AppendToTimeline.assert_not_called()

    def test_unknown_item_count_is_not_an_empty_track(self):
        self.timeline.GetItemListInTrack.side_effect = RuntimeError("offline")
        self.assertFalse(self.place())
        self.pool.AppendToTimeline.assert_not_called()

    def test_unknown_track_count_is_not_an_empty_timeline(self):
        self.timeline.GetTrackCount.return_value = None
        self.assertFalse(self.place())
        self.timeline.AddTrack.assert_not_called()
        self.pool.AppendToTimeline.assert_not_called()

    def test_switch_during_item_check_blocks_append(self):
        self.timeline.GetItemListInTrack.return_value = []
        self.timeline.GetUniqueId.side_effect = ["first", "first", "second"]
        self.assertFalse(self.place())
        self.pool.AppendToTimeline.assert_not_called()
