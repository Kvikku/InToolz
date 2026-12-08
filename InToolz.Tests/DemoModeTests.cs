using System.Text.Json.Nodes;
using InToolz.Graph.DemoMode;
using InToolz.Graph.IntuneHelperClasses;
using Microsoft.Graph.Beta;
using Microsoft.Graph.Beta.Models;
using Microsoft.Kiota.Abstractions.Authentication;
using static InToolz.Graph.IntuneHelperClasses.macOSShellScript;
using static InToolz.Utilities.Variables;

namespace InToolz.Tests;

/// <summary>
/// Demo Mode's fake Graph backend itself: telling demo clients apart from live ones, and list
/// paging behaving like Graph so code that pages is exercised the same way.
/// </summary>
public class DemoModeTests
{
    [Fact]
    public void IsDemoClient_DemoModeTenant_ReturnsTrue()
    {
        var (client, _) = DemoModeService.CreateSourceTenant();

        Assert.True(DemoModeService.IsDemoClient(client));
    }

    [Fact]
    public void IsDemoClient_OtherClient_ReturnsFalse()
    {
        var client = new GraphServiceClient(new HttpClient(), new AnonymousAuthenticationProvider());

        Assert.False(DemoModeService.IsDemoClient(client));
        Assert.False(DemoModeService.IsDemoClient(null));
    }

    [Fact]
    public async Task SourceSeed_IncludesTheIosVppApp()
    {
        var (client, _) = DemoModeService.CreateSourceTenant();

        var apps = await client.DeviceAppManagement.MobileApps.GetAsync();

        var vpp = Assert.Single(apps!.Value!.OfType<IosVppApp>());
        Assert.Equal("Adobe Acrobat Reader", vpp.DisplayName);
    }

    [Fact]
    public async Task List_WithTop_ReturnsOnePageAndANextLink()
    {
        var graph = new DemoGraphTestClient();
        AddGroups(graph, "Group", 250);

        var page = await graph.Client.Groups.GetAsync(rc => rc.QueryParameters.Top = 100);

        Assert.Equal(100, page!.Value!.Count);
        Assert.NotNull(page.OdataNextLink);
    }

    [Fact]
    public async Task List_WithoutTop_UsesTheDefaultPageSize()
    {
        var graph = new DemoGraphTestClient();
        AddGroups(graph, "Group", 150);

        var page = await graph.Client.Groups.GetAsync();

        Assert.Equal(100, page!.Value!.Count);
        Assert.NotNull(page.OdataNextLink);
    }

    [Fact]
    public async Task List_LastPage_HasNoNextLink()
    {
        var graph = new DemoGraphTestClient();
        AddGroups(graph, "Group", 40);

        var page = await graph.Client.Groups.GetAsync(rc => rc.QueryParameters.Top = 100);

        Assert.Equal(40, page!.Value!.Count);
        Assert.Null(page.OdataNextLink);
    }

    [Fact]
    public async Task List_FilterAcrossPages_EveryPageKeepsTheFilter()
    {
        var graph = new DemoGraphTestClient();
        AddGroups(graph, "Sales", 120);
        AddGroups(graph, "Finance", 130);

        var first = await graph.Client.Groups.GetAsync(rc =>
        {
            rc.QueryParameters.Filter = "contains(displayName, 'Sales')";
            rc.QueryParameters.Top = 50;
        });

        var groups = new List<Group>();
        var iterator = Microsoft.Graph.PageIterator<Group, GroupCollectionResponse>.CreatePageIterator(graph.Client, first!, group =>
        {
            groups.Add(group);
            return true;
        });
        await iterator.IterateAsync();

        Assert.Equal(120, groups.Count);
        Assert.All(groups, g => Assert.StartsWith("Sales", g.DisplayName));
        Assert.Equal(120, groups.Select(g => g.Id).Distinct().Count());
    }

    /// <summary>
    /// Regression test for the deviceManagementScript-family "groupAssignments" endpoint gap:
    /// AssignGroupsToSingleShellScriptmacOS reads existing assignments via GET .../groupAssignments
    /// (a legacy flat shape, distinct from the standard .../assignments endpoint every other
    /// content type uses) before merging in the new ones. Before this endpoint was wired up, that
    /// GET 404'd and the whole assign call threw, so nothing ever got assigned in Demo Mode.
    /// </summary>
    [Fact]
    public async Task AssignGroupsToMacOSShellScript_PreexistingAssignment_MergesWithNewOne()
    {
        var graph = new DemoGraphTestClient();
        var scriptId = Guid.NewGuid().ToString();
        graph.Store.Add("deviceShellScripts", new JsonObject
        {
            ["id"] = scriptId,
            ["@odata.type"] = "#microsoft.graph.deviceShellScript",
            ["displayName"] = "Install Company Portal (macOS)"
        });
        var existingGroupId = Guid.NewGuid().ToString();
        graph.Store.GetAssignments("deviceShellScripts", scriptId).Add(new JsonObject
        {
            ["id"] = Guid.NewGuid().ToString(),
            ["target"] = new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.groupAssignmentTarget",
                ["groupId"] = existingGroupId
            }
        });
        var newGroupId = Guid.NewGuid().ToString();

        await AssignGroupsToSingleShellScriptmacOS(scriptId, "Install Company Portal (macOS)", new List<string> { newGroupId }, graph.Client);

        var details = await GetMacOSShellScriptAssignmentDetailsAsync(graph.Client, scriptId);
        Assert.NotNull(details);
        Assert.Equal(2, details!.Count);
        Assert.Contains(details, a => a.GroupId == existingGroupId);
        Assert.Contains(details, a => a.GroupId == newGroupId);
    }

    [Fact]
    public async Task AssignGroupsToMacOSShellScript_AllDevicesVirtualGroup_RoundTripsAsAllDevices()
    {
        var graph = new DemoGraphTestClient();
        var scriptId = Guid.NewGuid().ToString();
        graph.Store.Add("deviceShellScripts", new JsonObject
        {
            ["id"] = scriptId,
            ["@odata.type"] = "#microsoft.graph.deviceShellScript",
            ["displayName"] = "Install Company Portal (macOS)"
        });

        await AssignGroupsToSingleShellScriptmacOS(scriptId, "Install Company Portal (macOS)", new List<string> { allDevicesVirtualGroupID }, graph.Client);

        var details = await GetMacOSShellScriptAssignmentDetailsAsync(graph.Client, scriptId);
        var assignment = Assert.Single(details!);
        Assert.Equal("All Devices", assignment.TargetType);
    }

    /// <summary>
    /// Regression test for the deviceManagementScriptAssignments assign-body gap: the Graph SDK
    /// serializes PowerShellScriptsHelper's assign call under the "deviceManagementScriptAssignments"
    /// key, not "assignments"/"mobileAppAssignments". Before HandleAssign recognized that key, the
    /// call still returned 204 but silently stored an empty list, wiping any existing assignment.
    /// </summary>
    [Fact]
    public async Task AssignGroupsToPowerShellScript_PreexistingAssignment_MergesWithNewOne()
    {
        var graph = new DemoGraphTestClient();
        var scriptId = Guid.NewGuid().ToString();
        graph.Store.Add("deviceManagementScripts", new JsonObject
        {
            ["id"] = scriptId,
            ["@odata.type"] = "#microsoft.graph.deviceManagementScript",
            ["displayName"] = "Rename Local Admin Account.ps1"
        });
        var existingGroupId = Guid.NewGuid().ToString();
        graph.Store.GetAssignments("deviceManagementScripts", scriptId).Add(new JsonObject
        {
            ["id"] = Guid.NewGuid().ToString(),
            ["target"] = new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.groupAssignmentTarget",
                ["groupId"] = existingGroupId
            }
        });
        var newGroupId = Guid.NewGuid().ToString();

        await PowerShellScriptsHelper.AssignGroupsToSinglePowerShellScript(scriptId, "Rename Local Admin Account.ps1", new List<string> { newGroupId }, graph.Client);

        var details = await PowerShellScriptsHelper.GetPowerShellScriptAssignmentDetailsAsync(graph.Client, scriptId);
        Assert.NotNull(details);
        Assert.Equal(2, details!.Count);
        Assert.Contains(details, a => a.GroupId == existingGroupId);
        Assert.Contains(details, a => a.GroupId == newGroupId);
    }

    /// <summary>
    /// Same bug class as above, but for the "deviceHealthScriptAssignments" key that Proactive
    /// Remediation's assign call serializes to.
    /// </summary>
    [Fact]
    public async Task AssignGroupsToProactiveRemediation_PreexistingAssignment_MergesWithNewOne()
    {
        var graph = new DemoGraphTestClient();
        var scriptId = Guid.NewGuid().ToString();
        graph.Store.Add("deviceHealthScripts", new JsonObject
        {
            ["id"] = scriptId,
            ["@odata.type"] = "#microsoft.graph.deviceHealthScript",
            ["displayName"] = "Detect and Fix Disk Space Issues"
        });
        var existingGroupId = Guid.NewGuid().ToString();
        graph.Store.GetAssignments("deviceHealthScripts", scriptId).Add(new JsonObject
        {
            ["id"] = Guid.NewGuid().ToString(),
            ["target"] = new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.groupAssignmentTarget",
                ["groupId"] = existingGroupId
            }
        });
        var newGroupId = Guid.NewGuid().ToString();

        await ProactiveRemediationsHelper.AssignGroupsToSingleProactiveRemediation(scriptId, "Detect and Fix Disk Space Issues", new List<string> { newGroupId }, graph.Client);

        var details = await ProactiveRemediationsHelper.GetProactiveRemediationAssignmentDetailsAsync(graph.Client, scriptId);
        Assert.NotNull(details);
        Assert.Equal(2, details!.Count);
        Assert.Contains(details, a => a.GroupId == existingGroupId);
        Assert.Contains(details, a => a.GroupId == newGroupId);
    }

    /// <summary>
    /// Regression test for Autopilot profiles' assign path: they POST one new assignment at a
    /// time straight to the bare ".../assignments" collection (no batch "/assign" action) because
    /// the content type doesn't support batch assign. Before Demo Mode's router had a POST handler
    /// for that bare collection path, every such POST 404'd and the whole assign call threw.
    /// </summary>
    [Fact]
    public async Task AssignGroupsToWindowsAutoPilotProfile_PreexistingAssignment_MergesWithNewOne()
    {
        var graph = new DemoGraphTestClient();
        var profileId = Guid.NewGuid().ToString();
        graph.Store.Add("windowsAutopilotDeploymentProfiles", new JsonObject
        {
            ["id"] = profileId,
            ["@odata.type"] = "#microsoft.graph.azureADWindowsAutopilotDeploymentProfile",
            ["displayName"] = "Standard Autopilot - User-Driven"
        });
        var existingGroupId = Guid.NewGuid().ToString();
        graph.Store.GetAssignments("windowsAutopilotDeploymentProfiles", profileId).Add(new JsonObject
        {
            ["id"] = Guid.NewGuid().ToString(),
            ["target"] = new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.groupAssignmentTarget",
                ["groupId"] = existingGroupId
            }
        });
        var newGroupId = Guid.NewGuid().ToString();

        await WindowsAutoPilotHelper.AssignGroupsToSingleWindowsAutoPilotProfile(profileId, "Standard Autopilot - User-Driven", new List<string> { newGroupId }, graph.Client);

        var details = await WindowsAutoPilotHelper.GetWindowsAutoPilotAssignmentDetailsAsync(graph.Client, profileId);
        Assert.NotNull(details);
        Assert.Equal(2, details!.Count);
        Assert.Contains(details, a => a.GroupId == existingGroupId);
        Assert.Contains(details, a => a.GroupId == newGroupId);
    }

    /// <summary>
    /// Same individual-POST bug class as the Autopilot test above, for Apple BYOD enrollment
    /// profiles, which also don't support batch assign.
    /// </summary>
    [Fact]
    public async Task AssignGroupsToAppleBYODEnrollmentProfile_PreexistingAssignment_MergesWithNewOne()
    {
        var graph = new DemoGraphTestClient();
        var profileId = Guid.NewGuid().ToString();
        graph.Store.Add("appleUserInitiatedEnrollmentProfiles", new JsonObject
        {
            ["id"] = profileId,
            ["@odata.type"] = "#microsoft.graph.appleUserInitiatedEnrollmentProfile",
            ["displayName"] = "Corporate BYOD Enrollment"
        });
        var existingGroupId = Guid.NewGuid().ToString();
        graph.Store.GetAssignments("appleUserInitiatedEnrollmentProfiles", profileId).Add(new JsonObject
        {
            ["id"] = Guid.NewGuid().ToString(),
            ["target"] = new JsonObject
            {
                ["@odata.type"] = "#microsoft.graph.groupAssignmentTarget",
                ["groupId"] = existingGroupId
            }
        });
        var newGroupId = Guid.NewGuid().ToString();

        await AppleBYODEnrollmentProfileHelper.AssignGroupsToSingleAppleBYODEnrollmentProfile(profileId, "Corporate BYOD Enrollment", new List<string> { newGroupId }, graph.Client);

        var details = await AppleBYODEnrollmentProfileHelper.GetAppleBYODAssignmentDetailsAsync(graph.Client, profileId);
        Assert.NotNull(details);
        Assert.Equal(2, details!.Count);
        Assert.Contains(details, a => a.GroupId == existingGroupId);
        Assert.Contains(details, a => a.GroupId == newGroupId);
    }

    private static void AddGroups(DemoGraphTestClient graph, string prefix, int count)
    {
        for (var i = 0; i < count; i++)
        {
            graph.Store.Add("groups", new JsonObject
            {
                ["id"] = Guid.NewGuid().ToString(),
                ["@odata.type"] = "#microsoft.graph.group",
                ["displayName"] = $"{prefix} {i:D3}"
            });
        }
    }
}
