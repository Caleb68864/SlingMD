using System;
using System.Collections.Generic;
using SlingMD.Outlook.Models;
using SlingMD.Outlook.Services;
using SlingMD.Tests.Infrastructure;
using Xunit;

namespace SlingMD.Tests.Services
{
    public class TaskServiceCoreTests
    {
        [Fact]
        public void GenerateObsidianTask_WhenDisabled_ReturnsEmpty()
        {
            TaskService service = new TaskService(new ObsidianSettings());
            service.DisableTaskCreation();

            Assert.Equal(string.Empty, service.GenerateObsidianTask("Note"));
        }

        [Fact]
        public void ShouldCreateTasks_TracksInitializationAndDisable()
        {
            TaskService service = new TaskService(new ObsidianSettings());

            Assert.True(service.ShouldCreateTasks);
            service.DisableTaskCreation();
            Assert.False(service.ShouldCreateTasks);
            service.InitializeTaskSettings();
            Assert.True(service.ShouldCreateTasks);
        }

        [Fact]
        public void GenerateObsidianTask_EmptyDefaultTags_UsesFollowUp()
        {
            ObsidianSettings settings = new ObsidianSettings { DefaultTaskTags = new List<string>() };
            TaskService service = new TaskService(settings);

            Assert.Contains("#FollowUp", service.GenerateObsidianTask("Note"));
        }

        [Fact]
        public void GenerateObsidianTask_UsesConfiguredDefaultTags()
        {
            ObsidianSettings settings = new ObsidianSettings { DefaultTaskTags = new List<string> { "A", "B" } };
            TaskService service = new TaskService(settings);

            Assert.Contains("#A #B", service.GenerateObsidianTask("Note"));
        }

        [Fact]
        public void GenerateObsidianTask_UsesFixedClockDates()
        {
            ObsidianSettings settings = new ObsidianSettings();
            FakeClock clock = new FakeClock(new DateTime(2026, 3, 2, 9, 0, 0));
            TaskService service = new TaskService(settings, null, clock);
            service.InitializeTaskSettings(dueDays: 3, reminderDays: 1, reminderHour: 8, useRelativeReminder: false);

            string line = service.GenerateObsidianTask("Note");

            Assert.Contains("➕ 2026-03-02", line);
            Assert.Contains("🛫 2026-03-03", line);
            Assert.Contains("📅 2026-03-05", line);
        }

        [Theory]
        [InlineData("")]
        [InlineData("   ")]
        public void GenerateObsidianTask_EmptyOrWhitespaceFileName_HasNoWikiLink(string fileName)
        {
            TaskService service = new TaskService(new ObsidianSettings());

            Assert.DoesNotContain("[[", service.GenerateObsidianTask(fileName));
        }
    }
}
