using System;
using System.Diagnostics;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;
using Moq;
using NATS.Client.Core;
using openrmf_read_api.Classes;
using openrmf_read_api.Controllers;
using openrmf_read_api.Data;
using openrmf_read_api.Models;
using Xunit;

namespace tests.Classes;

public class NatsIntegrationTests
{
    public static bool Enabled => Environment.GetEnvironmentVariable("NATS_INTEGRATION_TESTS") == "1";

    [Fact(SkipUnless = nameof(Enabled), Skip = "Set NATS_INTEGRATION_TESTS=1 and NATSSERVERURL to an isolated NATS server.")]
    public async Task RequestReply_PreservesSubjectsPayloadsAndCompressedResponses()
    {
        await using var responder = NATSClient.GetNATSClient();
        await using var subscription = await responder.Connection.SubscribeCoreAsync<byte[]>(
            "openrmf.>", serializer: NatsDefaultSerializer<byte[]>.Default,
            cancellationToken: TestContext.Current.CancellationToken);
        await responder.PingAsync(TestContext.Current.CancellationToken);

        async Task<T> Exchange<T>(Task<T> request, string subject, string payload, string response)
        {
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            var message = await subscription.Msgs.ReadAsync(timeout.Token);
            Assert.Equal(subject, message.Subject);
            Assert.Equal(payload, Encoding.UTF8.GetString(message.Data));
            await message.ReplyAsync(Encoding.UTF8.GetBytes(Compression.CompressString(response)),
                serializer: NatsDefaultSerializer<byte[]>.Default);
            return await request.WaitAsync(TimeSpan.FromSeconds(5));
        }

        var score = await Exchange(NATSClient.GetChecklistScore("a1"), "openrmf.score.read", "a1", "{\"artifactId\":\"a1\"}");
        Assert.Equal("a1", score.artifactId);
        var scores = await Exchange(NATSClient.GetSystemScores("s1"), "openrmf.scores.system", "s1", "[{\"artifactId\":\"a1\"}]");
        Assert.Equal("a1", Assert.Single(scores).artifactId);
        var vulnerabilities = await Exchange(NATSClient.GetCCIListing("AC"), "openrmf.compliance.cci.control", "AC", "[\"V-1\"]");
        Assert.Equal("V-1", Assert.Single(vulnerabilities));
        var ccis = await Exchange(NATSClient.GetCCIListing(), "openrmf.compliance.cci", "\"\"", "[{\"cciId\":\"CCI-1\"}]");
        Assert.Equal("CCI-1", Assert.Single(ccis).cciId);
        var controls = await Exchange(NATSClient.GetControlRecords("low", true), "openrmf.controls",
            "{\"impactLevel\":\"low\",\"pii\":true}", "[{\"number\":\"AC-1\"}]");
        Assert.Equal("AC-1", Assert.Single(controls).number);
        var cci = await Exchange(NATSClient.GetCCIItemReferences("CCI-1"), "openrmf.compliance.cci.references",
            "CCI-1", "{\"cciId\":\"CCI-1\"}");
        Assert.Equal("CCI-1", cci.cciId);
        var template = await Exchange(NATSClient.GetArtifactByTemplateTitle("template"), "openrmf.template.read",
            "template", "<CHECKLIST/>");
        Assert.Equal("<CHECKLIST/>", template);
    }

    [Fact(SkipUnless = nameof(Enabled), Skip = "Set NATS_INTEGRATION_TESTS=1 and NATSSERVERURL to an isolated NATS server.")]
    public async Task DeleteArtifact_PublishesRawIdsAndCompressedAudit()
    {
        await using var subscriber = NATSClient.GetNATSClient();
        await using var subscription = await subscriber.Connection.SubscribeCoreAsync<byte[]>(
            "openrmf.>", serializer: NatsDefaultSerializer<byte[]>.Default,
            cancellationToken: TestContext.Current.CancellationToken);
        await subscriber.PingAsync(TestContext.Current.CancellationToken);
        await using var publisher = NATSClient.GetNATSClient();
        var repository = new Mock<IArtifactRepository>();
        repository.Setup(r => r.GetArtifact("a1")).ReturnsAsync(new Artifact { systemGroupId = "s1" });
        repository.Setup(r => r.DeleteArtifact("a1")).ReturnsAsync(true);
        var controller = new SaveController(repository.Object, Mock.Of<ISystemGroupRepository>(),
            NullLogger<SaveController>.Instance, Options.Create(new NATSServer { connection = publisher }));
        controller.ControllerContext = new ControllerContext { HttpContext = new DefaultHttpContext() };

        Assert.IsType<OkResult>(await controller.DeleteArtifact("a1"));
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        var deleted = await subscription.Msgs.ReadAsync(timeout.Token);
        var count = await subscription.Msgs.ReadAsync(timeout.Token);
        var audit = await subscription.Msgs.ReadAsync(timeout.Token);
        Assert.Equal("openrmf.checklist.delete", deleted.Subject);
        Assert.Equal("a1", Encoding.UTF8.GetString(deleted.Data));
        Assert.Equal("openrmf.system.count.delete", count.Subject);
        Assert.Equal("s1", Encoding.UTF8.GetString(count.Data));
        Assert.Equal("openrmf.audit.save", audit.Subject);
        Assert.Contains("delete checklist", Compression.DecompressString(Encoding.UTF8.GetString(audit.Data)));
    }

    [Fact(SkipUnless = nameof(Enabled), Skip = "Set NATS_INTEGRATION_TESTS=1 and NATSSERVERURL to an isolated NATS server.")]
    public async Task RequestReply_ReportsNoResponderAndTimeout()
    {
        await Assert.ThrowsAsync<NatsNoRespondersException>(() => NATSClient.GetCCIListing());

        await using var responder = NATSClient.GetNATSClient();
        await using var subscription = await responder.Connection.SubscribeCoreAsync<byte[]>("openrmf.compliance.cci",
            cancellationToken: TestContext.Current.CancellationToken);
        await responder.PingAsync(TestContext.Current.CancellationToken);
        var stopwatch = Stopwatch.StartNew();
        var request = NATSClient.GetCCIListing();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
        await subscription.Msgs.ReadAsync(timeout.Token);
        await Assert.ThrowsAsync<NatsNoReplyException>(() => request.WaitAsync(TimeSpan.FromSeconds(6),
            TestContext.Current.CancellationToken));
        Assert.InRange(stopwatch.Elapsed, TimeSpan.FromSeconds(2.5), TimeSpan.FromSeconds(6));
    }
}
