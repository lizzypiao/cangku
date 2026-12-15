"""
企业微信官方标准消息加解密、签名校验与严验返回码的文件推送客户端 (V1.3)
终审加固：
send_file_to_user 严格核对 media/upload 与 message/send 两步 JSON 业务返回码 (errcode == 0, media_id 非空, invaliduser 为空)；
任何接口业务拒绝一律抛出带 errcode/errmsg 的异常由持久队列记为 failed，绝不误报“已送达”假成功！
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import struct
import time
from pathlib import Path
from urllib import request as urlrequest
from xml.etree import ElementTree as ET

from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes


class WeComCryptoError(Exception):
    """企业微信验签或加解密失败。"""


class WeComCrypto:
    BLOCK_SIZE = 32

    def __init__(self, token: str, encoding_aes_key: str, corp_id: str):
        self.token = (token or "").strip()
        self.corp_id = (corp_id or "").strip()
        raw_key = (encoding_aes_key or "").strip()
        if len(raw_key) != 43:
            raise WeComCryptoError("EncodingAESKey 长度必须为 43 位字符")
        try:
            self.aes_key = base64.b64decode(raw_key + "=")
        except Exception as exc:
            raise WeComCryptoError(f"EncodingAESKey Base64 解码失败：{exc}") from exc
        if len(self.aes_key) != 32:
            raise WeComCryptoError("解码后的 AES 密钥长度不为 32 字节")
        self.iv = self.aes_key[:16]

    def compute_signature(self, timestamp: str, nonce: str, encrypt_text: str) -> str:
        arr = sorted([self.token, str(timestamp), str(nonce), str(encrypt_text)])
        sha = hashlib.sha1("".join(arr).encode("utf-8"))
        return sha.hexdigest()

    def verify_signature(self, msg_signature: str, timestamp: str, nonce: str, encrypt_text: str) -> None:
        expected = self.compute_signature(timestamp, nonce, encrypt_text)
        if not hmac.compare_digest(expected, (msg_signature or "").strip()):
            raise WeComCryptoError("企业微信消息签名校验失败 (signature mismatch)")

    @classmethod
    def _pkcs7_pad(cls, data: bytes) -> bytes:
        pad_len = cls.BLOCK_SIZE - (len(data) % cls.BLOCK_SIZE)
        if pad_len == 0:
            pad_len = cls.BLOCK_SIZE
        return data + bytes([pad_len] * pad_len)

    @classmethod
    def _pkcs7_unpad(cls, data: bytes) -> bytes:
        if not data or len(data) % cls.BLOCK_SIZE != 0:
            raise WeComCryptoError("密文长度不是 32 字节的整数倍")
        pad_len = data[-1]
        if pad_len < 1 or pad_len > cls.BLOCK_SIZE:
            raise WeComCryptoError("PKCS#7 填充值非法")
        if data[-pad_len:] != bytes([pad_len] * pad_len):
            raise WeComCryptoError("PKCS#7 填充字节校验不一致")
        return data[:-pad_len]

    def encrypt(self, plaintext: str) -> str:
        msg_bytes = plaintext.encode("utf-8")
        corp_bytes = self.corp_id.encode("utf-8")
        rand16 = os.urandom(16)
        len_bytes = struct.pack(">I", len(msg_bytes))
        raw = self._pkcs7_pad(rand16 + len_bytes + msg_bytes + corp_bytes)
        cipher = Cipher(algorithms.AES(self.aes_key), modes.CBC(self.iv))
        encryptor = cipher.encryptor()
        ct = encryptor.update(raw) + encryptor.finalize()
        return base64.b64encode(ct).decode("utf-8")

    def decrypt(self, encrypt_text: str) -> str:
        try:
            ct = base64.b64decode(encrypt_text)
        except Exception as exc:
            raise WeComCryptoError("密文 Base64 解码失败") from exc
        cipher = Cipher(algorithms.AES(self.aes_key), modes.CBC(self.iv))
        decryptor = cipher.decryptor()
        padded = decryptor.update(ct) + decryptor.finalize()
        plain = self._pkcs7_unpad(padded)
        if len(plain) < 20:
            raise WeComCryptoError("解密后数据长度不足")
        msg_len = struct.unpack(">I", plain[16:20])[0]
        if 20 + msg_len > len(plain):
            raise WeComCryptoError("解密消息长度字段越界")
        msg_bytes = plain[20 : 20 + msg_len]
        receive_id = plain[20 + msg_len :].decode("utf-8", errors="replace")
        if receive_id != self.corp_id:
            raise WeComCryptoError(f"接收方 CorpID 不匹配（期望 {self.corp_id}，实际 {receive_id}）")
        return msg_bytes.decode("utf-8")

    def verify_url(self, msg_signature: str, timestamp: str, nonce: str, echostr: str) -> str:
        self.verify_signature(msg_signature, timestamp, nonce, echostr)
        return self.decrypt(echostr)

    def decrypt_callback_xml(self, msg_signature: str, timestamp: str, nonce: str, post_xml: str) -> dict[str, str]:
        try:
            outer = ET.fromstring(post_xml)
        except ET.ParseError as exc:
            raise WeComCryptoError("外层 XML 解析失败") from exc
        enc = outer.findtext("Encrypt")
        if not enc:
            raise WeComCryptoError("回调请求缺少 <Encrypt> 密文节点（拒绝未加密明文伪造回调）")
        self.verify_signature(msg_signature, timestamp, nonce, enc)
        inner_xml = self.decrypt(enc)
        try:
            inner = ET.fromstring(inner_xml)
        except ET.ParseError as exc:
            raise WeComCryptoError("内层消息 XML 解析失败") from exc
        return {child.tag: (child.text or "") for child in inner}

    def build_encrypted_reply_xml(self, reply_text: str, from_user: str, to_user: str, nonce: str | None = None) -> str:
        ts = str(int(time.time()))
        use_nonce = nonce or str(int.from_bytes(os.urandom(4), "big"))
        plain_xml = (
            f"<xml>"
            f"<ToUserName><![CDATA[{from_user}]]></ToUserName>"
            f"<FromUserName><![CDATA[{to_user}]]></FromUserName>"
            f"<CreateTime>{ts}</CreateTime>"
            f"<MsgType><![CDATA[text]]></MsgType>"
            f"<Content><![CDATA[{reply_text}]]></Content>"
            f"</xml>"
        )
        enc = self.encrypt(plain_xml)
        sig = self.compute_signature(ts, use_nonce, enc)
        return (
            f"<xml>"
            f"<Encrypt><![CDATA[{enc}]]></Encrypt>"
            f"<MsgSignature><![CDATA[{sig}]]></MsgSignature>"
            f"<TimeStamp>{ts}</TimeStamp>"
            f"<Nonce><![CDATA[{use_nonce}]]></Nonce>"
            f"</xml>"
        )


from .smart_assist import WECOM_ERRCODE_PLAIN_MAP
class WeComApiClient:
    """严格核验业务返回码（要求显式存在整型 errcode==0）的企业微信主动接口客户端。"""

    def __init__(self, corp_id: str, corp_secret: str, agent_id: str):
        self.corp_id = (corp_id or "").strip()
        self.corp_secret = (corp_secret or "").strip()
        self.agent_id = str(agent_id or "").strip()

    def is_configured(self) -> bool:
        return bool(self.corp_id and self.corp_secret and self.agent_id)

    @staticmethod
    def _require_errcode_zero(payload: object, api_label: str) -> dict:
        if not isinstance(payload, dict) or "errcode" not in payload:
            raise RuntimeError(f"{api_label}回包格式非法（缺少 errcode 字段）")
        code = payload["errcode"]
        if type(code) is not int or code != 0:
            plain_tip = f" 👉 {WECOM_ERRCODE_PLAIN_MAP[code]}" if isinstance(code, int) and code in WECOM_ERRCODE_PLAIN_MAP else ""
            raise RuntimeError(f"{api_label}拒绝 (errcode={code}): {payload.get('errmsg', '未知错误')}{plain_tip}")
        return payload

    def get_access_token(self) -> str:
        url = f"https://qyapi.weixin.qq.com/cgi-bin/gettoken?corpid={self.corp_id}&corpsecret={self.corp_secret}"
        with urlrequest.urlopen(url, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        self._require_errcode_zero(data, "获取企微 access_token 接口")
        tok = str(data.get("access_token") or "").strip()
        if not tok:
            raise RuntimeError("获取企微 access_token 接口未返回有效 access_token")
        return tok

    def download_media(self, media_id: str) -> bytes:
        token = self.get_access_token()
        url = f"https://qyapi.weixin.qq.com/cgi-bin/media/get?access_token={token}&media_id={media_id}"
        with urlrequest.urlopen(url, timeout=15) as resp:
            ctype = (resp.headers.get("Content-Type") or "").lower()
            body = resp.read()
        if "application/json" in ctype or body.lstrip().startswith(b"{"):
            try:
                err = json.loads(body.decode("utf-8"))
                self._require_errcode_zero(err, "拉取企微媒体文件接口")
            except json.JSONDecodeError:
                pass
        return body

    def send_file_to_user(self, user_id: str, file_path: Path) -> str:
        """
        向指定企业微信成员发送单据文件，严格核对上传与发送两步均显式返回 errcode == 0。
        成功时返回企微接口受理详情（如 msgid），任何字段缺失或业务拒绝均抛出 RuntimeError！
        """
        if not self.is_configured():
            raise RuntimeError("企业微信 Secret 或 AgentId 未配置")
        if not file_path.is_file():
            raise FileNotFoundError(f"待推送单据文件不存在：{file_path.name}")

        raw_touser = user_id[6:] if user_id.startswith("wecom:") else user_id
        if not raw_touser:
            raise RuntimeError("接收人企微账号为空")

        token = self.get_access_token()
        boundary = "----WeComSimpleERPBoundary" + os.urandom(6).hex()
        file_bytes = file_path.read_bytes()
        head = (
            f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="media"; filename="{file_path.name}"; filelength={len(file_bytes)}\r\n'
            f"Content-Type: application/octet-stream\r\n\r\n"
        ).encode("utf-8")
        tail = f"\r\n--{boundary}--\r\n".encode("utf-8")
        up_req = urlrequest.Request(
            f"https://qyapi.weixin.qq.com/cgi-bin/media/upload?access_token={token}&type=file",
            data=head + file_bytes + tail,
            headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
            method="POST",
        )
        with urlrequest.urlopen(up_req, timeout=15) as resp:
            up_res = json.loads(resp.read().decode("utf-8"))

        self._require_errcode_zero(up_res, "企微媒体上传接口")
        media_id = str(up_res.get("media_id") or "").strip()
        if not media_id:
            raise RuntimeError("企微媒体上传接口未返回有效 media_id")

        msg_payload = json.dumps(
            {
                "touser": raw_touser,
                "msgtype": "file",
                "agentid": int(self.agent_id) if self.agent_id.isdigit() else self.agent_id,
                "file": {"media_id": media_id},
            },
            ensure_ascii=False,
        ).encode("utf-8")
        send_req = urlrequest.Request(
            f"https://qyapi.weixin.qq.com/cgi-bin/message/send?access_token={token}",
            data=msg_payload,
            headers={"Content-Type": "application/json; charset=utf-8"},
            method="POST",
        )
        with urlrequest.urlopen(send_req, timeout=10) as resp:
            send_res = json.loads(resp.read().decode("utf-8"))

        self._require_errcode_zero(send_res, "企微消息发送接口")

        invalid_user = str(send_res.get("invaliduser") or "").strip()
        unlicensed_user = str(send_res.get("unlicenseduser") or "").strip()
        if invalid_user or unlicensed_user:
            raise RuntimeError(f"接收人未被企微接受 (invaliduser={invalid_user or unlicensed_user})")

        wx_msgid = str(send_res.get("msgid") or "").strip()
        return f"企微接口已接受(msgid={wx_msgid})" if wx_msgid else "企微接口已接受(errcode=0)"

    def send_text_to_user(self, touser: str, content: str) -> str:
        """向指定企业微信成员主动推送文本通知（用于定期低库存预警与经营播报）。"""
        if not self.is_configured():
            raise RuntimeError("企业微信 Secret 或 AgentId 未配置")
        raw_touser = touser[6:] if touser.startswith("wecom:") else touser
        raw_touser = raw_touser.strip() or "@all"
        token = self.get_access_token()
        payload = json.dumps(
            {
                "touser": raw_touser,
                "msgtype": "text",
                "agentid": int(self.agent_id) if self.agent_id.isdigit() else self.agent_id,
                "text": {"content": content},
            },
            ensure_ascii=False,
        ).encode("utf-8")
        req = urlrequest.Request(
            f"https://qyapi.weixin.qq.com/cgi-bin/message/send?access_token={token}",
            data=payload,
            headers={"Content-Type": "application/json; charset=utf-8"},
            method="POST",
        )
        with urlrequest.urlopen(req, timeout=10) as resp:
            send_res = json.loads(resp.read().decode("utf-8"))
        self._require_errcode_zero(send_res, "企微文本消息发送接口")
        invalid_user = str(send_res.get("invaliduser") or "").strip()
        unlicensed_user = str(send_res.get("unlicenseduser") or "").strip()
        if invalid_user or unlicensed_user:
            raise RuntimeError(f"接收人未被企微接受 (invaliduser={invalid_user or unlicensed_user})")
        wx_msgid = str(send_res.get("msgid") or "").strip()
        return f"企微接口已接受(msgid={wx_msgid})" if wx_msgid else "企微接口已接受(errcode=0)"
