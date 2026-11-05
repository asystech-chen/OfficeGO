// ToolAuth — TOTP verification client for the ASYS security service.
//
// Zero dependencies.  Works on .NET Framework 4.6+ (including 4.8, in-box on
// Windows 10 1903+/11) and on modern .NET.
//
//   var result = await ToolAuthClient.VerifyAsync("123456");
//   if (result.Ok) { ... } else { Console.WriteLine(result.Reason); }
//
// Protocol: POST {"totp","uuid","timestamp"} ; response
// {"success","uuid","signature"|"serverSignature","message"} where the server
// signs the canonical JSON of {success, uuid} with RSA PKCS#1 v1.5 / SHA-256.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

#if NETFRAMEWORK
using System.Net;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
#else
using System.Text.Json;
#endif

namespace ToolAuth
{
    public static class ToolAuthReasons
    {
        public const string Ok = "ok";
        public const string InvalidInput = "invalid_input";
        public const string Rejected = "rejected";
        public const string UuidMismatch = "uuid_mismatch";
        public const string Signature = "signature";
        public const string BadResponse = "bad_response";
        public const string HttpError = "http_error";
        public const string Timeout = "timeout";
        public const string Network = "network";
    }

    public sealed class ToolAuthOptions
    {
        public string ServerUrl { get; set; } = "https://security.asystech.cn";
        public double TimeoutSeconds { get; set; } = 10.0;
        public string PublicKeyPem { get; set; } = PinnedKeys.ServerPublicKeyPem;
        public string UserAgent { get; set; } =
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 " +
            "(KHTML, like Gecko) Chrome/110.0.0.0 Safari/537.36";
    }

    public sealed class ToolAuthResult
    {
        public bool Ok { get; private set; }
        public string Reason { get; private set; }
        public string Message { get; private set; }
        public string Uuid { get; private set; }
        public int? HttpStatus { get; private set; }

        internal static ToolAuthResult Success(string message, string uuid, int status)
        {
            return new ToolAuthResult
            {
                Ok = true,
                Reason = ToolAuthReasons.Ok,
                Message = string.IsNullOrEmpty(message) ? "验证通过" : message,
                Uuid = uuid,
                HttpStatus = status
            };
        }

        internal static ToolAuthResult Failure(string reason, string message, string uuid = null, int? status = null)
        {
            return new ToolAuthResult
            {
                Ok = false,
                Reason = reason,
                Message = message,
                Uuid = uuid,
                HttpStatus = status
            };
        }
    }

    public static class PinnedKeys
    {
        // ASYS security service public key (RSA 4096, PKCS#1 v1.5 / SHA-256).
        public const string ServerPublicKeyPem =
            "-----BEGIN PUBLIC KEY-----\n" +
            "MIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEAjS7DGFoDFqFhEuvLlJ9RXjiFj6tBhp7lyq0l0+5IUazFciY0XN4umi+MQIp0yS7BtDvWjfRBY2PiqitBL/lgI9mk/A4IxREMcZegaZls+1n3z2TnULsZSndULhZm9XqXYfee1j0Bq8kUBrb++EqCVdxV2nsUykFxuLFrX/8/KYdIsinkYlZXvVBdUOcc748Q67k8BPoCwe+gQYeuhIKugQ0jJ0ZHUCN0nq/+LaILfZfEG0eLHRbu7amhDhCNIN9NCgFiizN2jagehLzBXrlEioeBoIxun9GvWonAiNlJ9xUEgt61e9Wzve9YlcJANBLwBGl35HSg2Ax8eEXw7SPJWgET+tATMMWIfD/XF9Mfoi5Z1rLMTyGleK14GCZrPLDpVqysb9VdJrE13ikPxIIusnS7Rz5JnciGtDXZSkOiUSL/uhBw9Wx/rziK4fzQrBm50ZkEIDCf/eY5sp8VtnwdSG9u46NpmiGwlR5SXTIpTjAwgkBOoA1LlxGOAlnRz+swFllP4Qw2p/y2oLb04RsafLth72t4Lvxd+VXjdUE7vcne607fYRirnCZ7YyQDbWj/jORPo4odkeXy3jWfRgmliECKHb1FSJhPejkmhrA7SLiS8buGj2P+5jwvC1LAmnnw9kyLI0b3zelIK1szRInVCITff51EWIfUWIitSYLmsjkCAwEAAQ==\n" +
            "-----END PUBLIC KEY-----\n";
    }

    public static class ToolAuthCrypto
    {
        /// <summary>Canonical bytes the server signs: {"success":..,"uuid":".."}.</summary>
        public static byte[] CanonicalPayload(bool success, string uuid)
        {
            return Encoding.UTF8.GetBytes(
                "{\"success\":" + (success ? "true" : "false") +
                ",\"uuid\":\"" + JsonEscape(uuid) + "\"}");
        }

        /// <summary>Load an RSA public key from SPKI or PKCS#1 PEM.</summary>
        public static RSA LoadPublicKey(string pem)
        {
            if (string.IsNullOrWhiteSpace(pem))
            {
                throw new ArgumentException("public key PEM is empty", nameof(pem));
            }

            bool pkcs1 = pem.IndexOf("BEGIN RSA PUBLIC KEY", StringComparison.Ordinal) >= 0;
            byte[] der = Convert.FromBase64String(StripPem(pem));

            RSA rsa = RSA.Create();
            if (pkcs1)
            {
                rsa.ImportParameters(ReadPkcs1(der));
            }
            else
            {
                rsa.ImportParameters(ReadSubjectPublicKeyInfo(der));
            }
            return rsa;
        }

        internal static void VerifySignature(RSA key, bool success, string uuid, string signatureBase64)
        {
            byte[] signature = Convert.FromBase64String(signatureBase64);
            byte[] payload = CanonicalPayload(success, uuid);
            if (!key.VerifyData(payload, signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1))
            {
                throw new CryptographicException("signature verification failed");
            }
        }

        private static string StripPem(string pem)
        {
            var sb = new StringBuilder(pem.Length);
            foreach (string line in pem.Split('\n'))
            {
                string trimmed = line.Trim();
                if (trimmed.Length == 0 || trimmed.StartsWith("-----", StringComparison.Ordinal))
                {
                    continue;
                }
                sb.Append(trimmed);
            }
            return sb.ToString();
        }

        private static RSAParameters ReadSubjectPublicKeyInfo(byte[] der)
        {
            var outer = new DerReader(der);
            byte[] sequence = outer.ReadValue(0x30);

            var inner = new DerReader(sequence);
            inner.ReadValue(0x30);              // AlgorithmIdentifier (rsaEncryption + NULL)
            byte[] bitString = inner.ReadValue(0x03);
            if (bitString.Length < 2 || bitString[0] != 0)
            {
                throw new CryptographicException("unsupported subjectPublicKey bit string");
            }

            var keyDer = new byte[bitString.Length - 1];
            Array.Copy(bitString, 1, keyDer, 0, keyDer.Length);
            return ReadPkcs1(keyDer);
        }

        private static RSAParameters ReadPkcs1(byte[] der)
        {
            var outer = new DerReader(der);
            byte[] sequence = outer.ReadValue(0x30);

            var inner = new DerReader(sequence);
            byte[] modulus = inner.ReadValue(0x02);
            byte[] exponent = inner.ReadValue(0x02);

            return new RSAParameters
            {
                Modulus = TrimLeadingZeros(modulus),
                Exponent = TrimLeadingZeros(exponent)
            };
        }

        private static byte[] TrimLeadingZeros(byte[] value)
        {
            int start = 0;
            while (start < value.Length - 1 && value[start] == 0)
            {
                start++;
            }
            if (start == 0)
            {
                return value;
            }
            var result = new byte[value.Length - start];
            Array.Copy(value, start, result, 0, result.Length);
            return result;
        }

        private static string JsonEscape(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }
            var sb = new StringBuilder(value.Length + 8);
            foreach (char c in value)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < 0x20)
                        {
                            sb.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                        }
                        else
                        {
                            sb.Append(c);
                        }
                        break;
                }
            }
            return sb.ToString();
        }

        private sealed class DerReader
        {
            private readonly byte[] _data;
            private int _pos;

            public DerReader(byte[] data)
            {
                _data = data;
            }

            public byte[] ReadValue(byte expectedTag)
            {
                if (_pos >= _data.Length)
                {
                    throw new CryptographicException("truncated DER");
                }
                byte tag = _data[_pos++];
                if (tag != expectedTag)
                {
                    throw new CryptographicException(
                        string.Format(CultureInfo.InvariantCulture, "unexpected DER tag 0x{0:x2}", tag));
                }
                int length = ReadLength();
                if (length < 0 || _pos + length > _data.Length)
                {
                    throw new CryptographicException("invalid DER length");
                }
                var value = new byte[length];
                Array.Copy(_data, _pos, value, 0, length);
                _pos += length;
                return value;
            }

            private int ReadLength()
            {
                if (_pos >= _data.Length)
                {
                    throw new CryptographicException("truncated DER length");
                }
                int first = _data[_pos++];
                if ((first & 0x80) == 0)
                {
                    return first;
                }
                int count = first & 0x7f;
                if (count == 0 || count > 4 || _pos + count > _data.Length)
                {
                    throw new CryptographicException("unsupported DER length");
                }
                int length = 0;
                for (int i = 0; i < count; i++)
                {
                    length = (length << 8) | _data[_pos++];
                }
                return length;
            }
        }
    }

    public static class ToolAuthClient
    {
        private static readonly HttpClient SharedClient = CreateClient();

        public static ToolAuthResult Verify(string code, ToolAuthOptions options = null)
        {
            return VerifyAsync(code, options).GetAwaiter().GetResult();
        }

        public static Task<ToolAuthResult> VerifyAsync(
            string code, ToolAuthOptions options = null, CancellationToken cancellationToken = default(CancellationToken))
        {
            return VerifyAsync(code, options, SharedClient, cancellationToken);
        }

        public static async Task<ToolAuthResult> VerifyAsync(
            string code, ToolAuthOptions options, HttpClient httpClient, CancellationToken cancellationToken)
        {
            options = options ?? new ToolAuthOptions();
            httpClient = httpClient ?? SharedClient;

            string normalized = NormalizeCode(code);
            if (!IsValidCode(normalized))
            {
                return ToolAuthResult.Failure(ToolAuthReasons.InvalidInput, "请输入 6 位数字验证码");
            }

            string clientUuid = Guid.NewGuid().ToString("D");
            string requestJson =
                "{\"totp\":\"" + normalized + "\",\"uuid\":\"" + clientUuid +
                "\",\"timestamp\":" + DateTimeOffset.UtcNow.ToUnixTimeMilliseconds().ToString(CultureInfo.InvariantCulture) + "}";

            int status;
            string responseText;

            using (var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken))
            {
                timeoutCts.CancelAfter(TimeSpan.FromSeconds(options.TimeoutSeconds));
                try
                {
                    using (var request = new HttpRequestMessage(HttpMethod.Post, options.ServerUrl))
                    {
                        request.Content = new StringContent(requestJson, Encoding.UTF8, "application/json");
                        if (!string.IsNullOrEmpty(options.UserAgent))
                        {
                            request.Headers.UserAgent.Clear();
                            request.Headers.UserAgent.ParseAdd(options.UserAgent);
                        }

                        using (HttpResponseMessage response = await httpClient
                            .SendAsync(request, HttpCompletionOption.ResponseContentRead, timeoutCts.Token)
                            .ConfigureAwait(false))
                        {
                            status = (int)response.StatusCode;
                            responseText = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                        }
                    }
                }
                catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
                {
                    return ToolAuthResult.Failure(ToolAuthReasons.Timeout, "连接超时，请检查网络或防火墙设置", clientUuid);
                }
                catch (HttpRequestException)
                {
                    return ToolAuthResult.Failure(ToolAuthReasons.Network, "无法连接到验证服务器，请检查网络连接", clientUuid);
                }
                catch (Exception)
                {
                    return ToolAuthResult.Failure(ToolAuthReasons.Network, "无法连接到验证服务器，请检查网络连接", clientUuid);
                }
            }

            if (status != 200)
            {
                return ToolAuthResult.Failure(
                    ToolAuthReasons.HttpError,
                    "验证服务返回 HTTP " + status.ToString(CultureInfo.InvariantCulture),
                    clientUuid,
                    status);
            }

            WireResponse wire;
            try
            {
                wire = ParseResponse(responseText);
            }
            catch (Exception)
            {
                return ToolAuthResult.Failure(ToolAuthReasons.BadResponse, "服务器返回了无效的响应", clientUuid);
            }

            if (!wire.Success)
            {
                return ToolAuthResult.Failure(
                    ToolAuthReasons.Rejected,
                    string.IsNullOrEmpty(wire.Message) ? "验证码错误或已过期" : wire.Message,
                    clientUuid);
            }

            if (!string.Equals(wire.Uuid, clientUuid, StringComparison.Ordinal))
            {
                return ToolAuthResult.Failure(
                    ToolAuthReasons.UuidMismatch, "服务器响应校验失败（UUID 不匹配）", clientUuid, status);
            }

            try
            {
                using (RSA key = ToolAuthCrypto.LoadPublicKey(options.PublicKeyPem))
                {
                    ToolAuthCrypto.VerifySignature(key, wire.Success, wire.Uuid, wire.Signature);
                }
            }
            catch (Exception)
            {
                return ToolAuthResult.Failure(
                    ToolAuthReasons.Signature, "服务器响应签名验证失败，可能存在安全风险", clientUuid, status);
            }

            return ToolAuthResult.Success(wire.Message, clientUuid, status);
        }

        private static string NormalizeCode(string code)
        {
            if (string.IsNullOrEmpty(code))
            {
                return string.Empty;
            }
            var sb = new StringBuilder(code.Length);
            foreach (char c in code)
            {
                if (!char.IsWhiteSpace(c))
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }

        private static bool IsValidCode(string code)
        {
            if (code == null || code.Length != 6)
            {
                return false;
            }
            foreach (char c in code)
            {
                if (c < '0' || c > '9')
                {
                    return false;
                }
            }
            return true;
        }

        private static HttpClient CreateClient()
        {
#if NETFRAMEWORK
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
#endif
            var handler = new HttpClientHandler { AllowAutoRedirect = true };
            var client = new HttpClient(handler) { Timeout = Timeout.InfiniteTimeSpan };
            return client;
        }

        private struct WireResponse
        {
            public bool Success;
            public string Uuid;
            public string Signature;
            public string Message;
        }

#if NETFRAMEWORK
        [DataContract]
        private sealed class WireResponseDto
        {
            [DataMember(Name = "success")] public bool? Success { get; set; }
            [DataMember(Name = "uuid")] public string Uuid { get; set; }
            [DataMember(Name = "signature")] public string Signature { get; set; }
            [DataMember(Name = "serverSignature")] public string ServerSignature { get; set; }
            [DataMember(Name = "message")] public string Message { get; set; }
        }

        private static WireResponse ParseResponse(string json)
        {
            if (string.IsNullOrEmpty(json))
            {
                throw new FormatException("empty response");
            }

            WireResponseDto dto;
            var serializer = new DataContractJsonSerializer(typeof(WireResponseDto));
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            {
                dto = (WireResponseDto)serializer.ReadObject(stream);
            }

            if (dto == null || !dto.Success.HasValue)
            {
                throw new FormatException("missing success");
            }

            string signature = !string.IsNullOrEmpty(dto.Signature) ? dto.Signature : dto.ServerSignature;
            if (string.IsNullOrEmpty(dto.Uuid) || string.IsNullOrEmpty(signature))
            {
                throw new FormatException("missing uuid or signature");
            }

            return new WireResponse
            {
                Success = dto.Success.Value,
                Uuid = dto.Uuid,
                Signature = signature,
                Message = dto.Message
            };
        }
#else
        private static WireResponse ParseResponse(string json)
        {
            using (JsonDocument doc = JsonDocument.Parse(json))
            {
                JsonElement root = doc.RootElement;
                if (root.ValueKind != JsonValueKind.Object)
                {
                    throw new FormatException("response is not an object");
                }

                JsonElement success;
                if (!root.TryGetProperty("success", out success) ||
                    (success.ValueKind != JsonValueKind.True && success.ValueKind != JsonValueKind.False))
                {
                    throw new FormatException("missing success");
                }

                string uuid = GetString(root, "uuid");
                string signature = GetString(root, "signature");
                if (string.IsNullOrEmpty(signature))
                {
                    signature = GetString(root, "serverSignature");
                }
                if (string.IsNullOrEmpty(uuid) || string.IsNullOrEmpty(signature))
                {
                    throw new FormatException("missing uuid or signature");
                }

                return new WireResponse
                {
                    Success = success.GetBoolean(),
                    Uuid = uuid,
                    Signature = signature,
                    Message = GetString(root, "message")
                };
            }
        }

        private static string GetString(JsonElement root, string name)
        {
            JsonElement value;
            if (root.TryGetProperty(name, out value) && value.ValueKind == JsonValueKind.String)
            {
                return value.GetString();
            }
            return null;
        }
#endif
    }
}
