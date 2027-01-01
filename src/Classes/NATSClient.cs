// Copyright (c) Cingulara LLC 2025 and Tutela LLC 2025. All rights reserved.
// Licensed under the GNU GENERAL PUBLIC LICENSE Version 3, 29 June 2007 license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using NATS.Client.Core;
using NATS.Net;
using Newtonsoft.Json;
using openrmf_read_api.Models;
using openrmf_read_api.Models.Compliance;

namespace openrmf_read_api.Classes
{
    public static class NATSClient
    {
        #region NATS Setup
        public static NatsOpts GetNATSOptions()
        {
            return new NatsOpts
            {
                Url = Environment.GetEnvironmentVariable("NATSSERVERURL") ?? NatsOpts.Default.Url,
                MaxReconnectRetry = -1,
                ReconnectWaitMin = TimeSpan.FromSeconds(2),
                ReconnectWaitMax = TimeSpan.FromSeconds(2),
                ReconnectJitter = TimeSpan.Zero,
                Name = "openrmf-api-read"
            };
        }

        public static NatsClient GetNATSClient()
        {
            var natsClient = new NatsClient(GetNATSOptions());
            var connection = natsClient.Connection;
            var hasConnected = 0;

            connection.ServerError += (sender, args) =>
            {
                Console.WriteLine($"NATS server error: {args.Error}");
                return ValueTask.CompletedTask;
            };

            connection.ConnectionOpened += (sender, args) =>
            {
                var eventName = Interlocked.Exchange(ref hasConnected, 1) == 0
                    ? "Connection opened"
                    : "Connection reconnected";
                Console.WriteLine($"NATS {eventName}: {args}");
                return ValueTask.CompletedTask;
            };

            connection.ConnectionDisconnected += (sender, args) =>
            {
                Console.WriteLine($"NATS connection disconnected: {args}");
                return ValueTask.CompletedTask;
            };

            connection.ReconnectFailed += (sender, args) =>
            {
                Console.WriteLine($"NATS reconnect attempt failed: {args}");
                return ValueTask.CompletedTask;
            };
            return natsClient;
        }
        #endregion

        private static async Task<string> RequestAsync(string subject, string payload, int timeoutMilliseconds)
        {
            await using var client = GetNATSClient();
            var reply = await client.RequestAsync<byte[], byte[]>(
                subject,
                Encoding.UTF8.GetBytes(payload),
                replyOpts: new NatsSubOpts { Timeout = TimeSpan.FromMilliseconds(timeoutMilliseconds) });
            reply.EnsureSuccess();
            return Compression.DecompressString(Encoding.UTF8.GetString(reply.Data));
        }

        public static async Task<Score> GetChecklistScore(string id)
        {
            return JsonConvert.DeserializeObject<Score>(await RequestAsync("openrmf.score.read", id, 10000));
        }

        public static async Task<List<string>> GetCCIListing(string control)
        {
            return JsonConvert.DeserializeObject<List<string>>(await RequestAsync("openrmf.compliance.cci.control", control, 10000));
        }

        public static async Task<List<Score>> GetSystemScores(string systemGroupId)
        {
            return JsonConvert.DeserializeObject<List<Score>>(await RequestAsync("openrmf.scores.system", systemGroupId, 10000));
        }

        public static async Task<List<CciItem>> GetCCIListing()
        {
            return JsonConvert.DeserializeObject<List<CciItem>>(await RequestAsync("openrmf.compliance.cci", JsonConvert.SerializeObject(""), 3000));
        }

        public static async Task<List<ControlSet>> GetControlRecords(string impactlevel, bool pii)
        {
            var filter = new Filter { impactLevel = impactlevel, pii = pii };
            return JsonConvert.DeserializeObject<List<ControlSet>>(await RequestAsync("openrmf.controls", JsonConvert.SerializeObject(filter), 3000));
        }

        public static async Task<CciItem> GetCCIItemReferences(string cciId)
        {
            return JsonConvert.DeserializeObject<CciItem>(await RequestAsync("openrmf.compliance.cci.references", cciId, 10000));
        }

        public static Task<string> GetArtifactByTemplateTitle(string title)
        {
            return RequestAsync("openrmf.template.read", title, 10000);
        }
    }
}
