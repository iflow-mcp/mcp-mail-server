#!/usr/bin/env node
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { ListToolsRequestSchema, CallToolRequestSchema } from '@modelcontextprotocol/sdk/types.js';
import Imap from 'imap';
import { EventEmitter } from 'events';
import { simpleParser } from 'mailparser';
import nodemailer from 'nodemailer';

class IMAPClient extends EventEmitter {
    imap = null;
    config;
    connected = false;
    authenticated = false;
    currentBox = null;
    constructor(config) {
        super();
        this.config = config;
    }
    async connect() {
        return new Promise((resolve, reject) => {
            console.error(`[IMAP] Connecting to ${this.config.host}:${this.config.port} (TLS: ${this.config.tls})`);
            const imapConfig = {
                user: this.config.username,
                password: this.config.password,
                host: this.config.host,
                port: this.config.port,
                tls: this.config.tls || false,
                connTimeout: this.config.connTimeout || 60000,
                authTimeout: this.config.authTimeout || 30000,
                keepalive: this.config.keepalive !== false
            };
            this.imap = new Imap(imapConfig);
            this.imap.once('ready', async () => {
                console.error('[IMAP] Connection ready');
                this.connected = true;
                this.authenticated = true;
                // 自动打开收件箱
                try {
                    await this.openBox('INBOX', true); // 只读方式打开
                    console.error('[IMAP] Auto-opened INBOX');
                }
                catch (error) {
                    console.error('[IMAP] Failed to auto-open INBOX:', error instanceof Error ? error.message : String(error));
                }
                resolve();
            });
            this.imap.once('error', (error) => {
                console.error('[IMAP] Connection error:', error.message);
                reject(new Error(`IMAP connection failed: ${error.message}`));
            });
            this.imap.once('end', () => {
                console.error('[IMAP] Connection ended');
                this.connected = false;
                this.authenticated = false;
                this.currentBox = null;
            });
            this.imap.connect();
        });
    }
    async openBox(boxName = 'INBOX', readOnly = false) {
        if (!this.imap || !this.authenticated) {
            throw new Error('Not connected or authenticated');
        }
        return new Promise((resolve, reject) => {
            this.imap.openBox(boxName, readOnly, (error, box) => {
                if (error) {
                    console.error(`[IMAP] Failed to open box ${boxName}:`, error.message);
                    reject(new Error(`Failed to open mailbox: ${error.message}`));
                    return;
                }
                console.error(`[IMAP] Opened box ${boxName}`);
                this.currentBox = boxName;
                const mailboxInfo = {
                    name: boxName,
                    messages: {
                        total: box.messages.total,
                        new: box.messages.new,
                        unseen: box.messages.unseen
                    },
                    permFlags: box.permFlags,
                    uidvalidity: box.uidvalidity,
                    uidnext: box.uidnext
                };
                resolve(mailboxInfo);
            });
        });
    }
    async getBoxes() {
        if (!this.imap || !this.authenticated) {
            throw new Error('Not connected or authenticated');
        }
        return new Promise((resolve, reject) => {
            this.imap.getBoxes((error, boxes) => {
                if (error) {
                    reject(new Error(`Failed to get boxes: ${error.message}`));
                    return;
                }
                resolve(boxes);
            });
        });
    }
    async search(criteria = ['ALL']) {
        if (!this.imap) {
            throw new Error('Not connected to IMAP server');
        }
        // 如果没有打开邮箱，自动打开收件箱
        if (!this.currentBox) {
            await this.openBox('INBOX', true);
        }
        return new Promise((resolve, reject) => {
            this.imap.search([criteria], (error, results) => {
                if (error) {
                    console.error('[IMAP] Search failed:', error.message);
                    reject(new Error(`Search failed: ${error.message}`));
                    return;
                }
                console.error(`[IMAP] Search found ${results.length} messages`);
                resolve(results);
            });
        });
    }
    async fetchMessages(uids, options = {}) {
        if (!this.imap) {
            throw new Error('Not connected to IMAP server');
        }
        // 如果没有打开邮箱，自动打开收件箱
        if (!this.currentBox) {
            await this.openBox('INBOX', true);
        }
        const fetchOptions = {
            bodies: options.bodies || ['HEADER', 'TEXT'],
            struct: options.struct !== false,
            envelope: options.envelope !== false,
            markSeen: options.markSeen || false,
            ...options
        };
        return new Promise((resolve, reject) => {
            const messages = [];
            const pendingMessages = new Map();
            if (uids.length === 0) {
                resolve(messages);
                return;
            }
            const fetch = this.imap.fetch(uids, fetchOptions);
            fetch.on('message', (msg, seqno) => {
                console.error(`[IMAP] Processing message ${seqno}`);
                let headers = {};
                let body = '';
                const rawChunks = [];
                const message = {
                    uid: 0,
                    id: seqno,
                    flags: [],
                    date: '',
                    size: 0
                };
                msg.on('body', (stream, info) => {
                    const chunks = [];
                    stream.on('data', (chunk) => {
                        chunks.push(chunk);
                        rawChunks.push(chunk); // 保存所有原始数据
                    });
                    stream.once('end', () => {
                        const buffer = Buffer.concat(chunks);
                        if (info.which === 'HEADER') {
                            // 头部需要字符串处理来解析
                            const bufferString = buffer.toString('utf8');
                            headers = this.parseHeaders(bufferString);
                        }
                        else if (info.which === 'TEXT') {
                            // 正文暂时保留字符串版本（备用）
                            body = buffer.toString('utf8');
                        }
                    });
                });
                msg.once('attributes', (attrs) => {
                    message.uid = attrs.uid;
                    message.flags = attrs.flags || [];
                    // 转换为中国东八区时间格式
                    const date = attrs.date || new Date();
                    message.date = date.toLocaleString('zh-CN', {
                        timeZone: 'Asia/Shanghai',
                        year: 'numeric',
                        month: '2-digit',
                        day: '2-digit',
                        hour: '2-digit',
                        minute: '2-digit',
                        second: '2-digit'
                    });
                    message.size = attrs.size || 0;
                });
                msg.once('end', () => {
                    console.error(`[IMAP] Message ${seqno} processed, preparing for parse`);
                    pendingMessages.set(seqno, {
                        message,
                        headers,
                        body,
                        rawBuffer: Buffer.concat(rawChunks)
                    });
                });
            });
            fetch.once('error', (error) => {
                console.error('[IMAP] Fetch error:', error.message);
                reject(new Error(`Fetch failed: ${error.message}`));
            });
            fetch.once('end', async () => {
                console.error(`[IMAP] Fetch completed, parsing ${pendingMessages.size} messages`);
                // 解析所有待处理的消息
                for (const [seqno, data] of pendingMessages) {
                    try {
                        // 使用 mailparser 解析完整的邮件原始Buffer，让mailparser自动处理编码
                        const parsedMail = await simpleParser(data.rawBuffer);
                        // 提取纯邮箱地址的辅助函数
                        const extractEmailAddress = (addressObj) => {
                            if (!addressObj)
                                return '';
                            // 处理数组情况
                            if (Array.isArray(addressObj)) {
                                return addressObj.map(addr => extractSingleEmail(addr)).filter(Boolean).join(', ');
                            }
                            return extractSingleEmail(addressObj);
                        };
                        // 从单个地址对象中提取邮箱地址
                        const extractSingleEmail = (addr) => {
                            if (!addr)
                                return '';
                            // 如果是字符串，尝试从中提取邮箱
                            if (typeof addr === 'string') {
                                // 匹配 "name" <email@domain.com> 或 email@domain.com 格式
                                const emailMatch = addr.match(/<([^>]+)>/) || addr.match(/([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/);
                                return emailMatch ? emailMatch[1] : addr;
                            }
                            // 如果是对象，优先取 address 属性
                            if (addr && typeof addr === 'object') {
                                if (addr.address)
                                    return addr.address;
                                if (addr.text) {
                                    // 从 text 中提取邮箱
                                    const emailMatch = addr.text.match(/<([^>]+)>/) || addr.text.match(/([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/);
                                    return emailMatch ? emailMatch[1] : addr.text;
                                }
                            }
                            return '';
                        };
                        messages.push({
                            ...data.message,
                            subject: parsedMail.subject || 'No Subject',
                            from: extractEmailAddress(parsedMail.from),
                            to: extractEmailAddress(parsedMail.to),
                            cc: extractEmailAddress(parsedMail.cc) || undefined,
                            bcc: extractEmailAddress(parsedMail.bcc) || undefined,
                            text: parsedMail.text,
                            html: parsedMail.html
                        });
                    }
                    catch (error) {
                        console.error(`[IMAP] Failed to parse message ${seqno}:`, error);
                        // 如果解析失败，返回基本信息和原始内容
                        messages.push({
                            ...data.message,
                            subject: data.headers['subject'] || 'Parse Failed',
                            from: data.headers['from'] || '',
                            to: data.headers['to'] || '',
                            cc: data.headers['cc'] || undefined,
                            bcc: data.headers['bcc'] || undefined,
                            text: data.body.trim()
                        });
                    }
                }
                console.error(`[IMAP] All messages parsed, returning ${messages.length} messages`);
                resolve(messages);
            });
        });
    }
    async getMessage(uid) {
        const messages = await this.fetchMessages([uid]);
        if (messages.length === 0) {
            throw new Error(`Message with UID ${uid} not found`);
        }
        return messages[0];
    }
    async deleteMessage(uid) {
        if (!this.imap) {
            throw new Error('Not connected to IMAP server');
        }
        // 如果没有打开邮箱，自动打开收件箱
        if (!this.currentBox) {
            await this.openBox('INBOX', false); // 需要写权限来删除
        }
        return new Promise((resolve, reject) => {
            this.imap.addFlags(uid, ['\\Deleted'], (error) => {
                if (error) {
                    console.error(`[IMAP] Failed to mark message ${uid} as deleted:`, error.message);
                    reject(new Error(`Failed to delete message: ${error.message}`));
                    return;
                }
                console.error(`[IMAP] Message ${uid} marked for deletion`);
                // 执行 expunge 来真正删除消息
                this.imap.expunge((expungeError) => {
                    if (expungeError) {
                        console.error('[IMAP] Failed to expunge:', expungeError.message);
                        reject(new Error(`Failed to expunge deleted messages: ${expungeError.message}`));
                        return;
                    }
                    console.error(`[IMAP] Message ${uid} deleted successfully`);
                    resolve();
                });
            });
        });
    }
    async getMessageCount() {
        if (!this.currentBox) {
            await this.openBox('INBOX', true);
        }
        const uids = await this.search(['ALL']);
        return uids.length;
    }
    async getUnseenMessages() {
        const unseenUids = await this.search(['UNSEEN']);
        return this.fetchMessages(unseenUids);
    }
    async getRecentMessages() {
        const recentUids = await this.search(['RECENT']);
        return this.fetchMessages(recentUids);
    }
    parseHeaders(headerText) {
        const headers = {};
        const lines = headerText.split('\r\n');
        let currentHeader = '';
        let currentValue = '';
        for (const line of lines) {
            if (line.match(/^\s/) && currentHeader) {
                // 继续上一个头部
                currentValue += ' ' + line.trim();
            }
            else {
                // 保存上一个头部
                if (currentHeader) {
                    headers[currentHeader.toLowerCase()] = currentValue.trim();
                }
                // 开始新的头部
                const colonIndex = line.indexOf(':');
                if (colonIndex > -1) {
                    currentHeader = line.substring(0, colonIndex).trim();
                    currentValue = line.substring(colonIndex + 1).trim();
                }
                else {
                    currentHeader = '';
                    currentValue = '';
                }
            }
        }
        // 保存最后一个头部
        if (currentHeader) {
            headers[currentHeader.toLowerCase()] = currentValue.trim();
        }
        return headers;
    }
    async disconnect() {
        if (!this.imap) {
            return; // 已经没有连接对象
        }
        if (!this.connected) {
            // 如果状态显示未连接，直接清理
            this.imap = null;
            this.authenticated = false;
            this.currentBox = null;
            return;
        }
        return new Promise((resolve) => {
            const timeout = setTimeout(() => {
                console.error('[IMAP] Disconnect timeout, forcing cleanup');
                this.connected = false;
                this.authenticated = false;
                this.currentBox = null;
                this.imap = null;
                resolve();
            }, 5000); // 5秒超时
            this.imap.once('end', () => {
                clearTimeout(timeout);
                console.error('[IMAP] Disconnected');
                this.connected = false;
                this.authenticated = false;
                this.currentBox = null;
                this.imap = null;
                resolve();
            });
            this.imap.once('error', (error) => {
                clearTimeout(timeout);
                console.error('[IMAP] Disconnect error:', error.message);
                this.connected = false;
                this.authenticated = false;
                this.currentBox = null;
                this.imap = null;
                resolve(); // 即使有错误也要resolve，因为目标是断开连接
            });
            try {
                this.imap.end();
            }
            catch (error) {
                clearTimeout(timeout);
                console.error('[IMAP] Error calling end():', error);
                this.connected = false;
                this.authenticated = false;
                this.currentBox = null;
                this.imap = null;
                resolve();
            }
        });
    }
    isConnected() {
        return this.connected && this.authenticated;
    }
    getCurrentBox() {
        return this.currentBox;
    }
    getCurrentUsername() {
        return this.config?.username || null;
    }
    // 保存邮件到指定文件夹（用于已发送邮件）
    async saveMessageToFolder(messageContent, folderName = 'INBOX.Sent') {
        if (!this.connected) {
            throw new Error('IMAP client is not connected');
        }
        return new Promise((resolve, reject) => {
            // 尝试打开目标文件夹
            this.imap.openBox(folderName, false, (err) => {
                if (err) {
                    // 如果文件夹不存在，尝试创建
                    console.warn(`[IMAP] Folder ${folderName} not found, trying to create it`);
                    this.imap.addBox(folderName, (createErr) => {
                        if (createErr) {
                            console.error(`[IMAP] Failed to create folder ${folderName}:`, createErr.message);
                            // 如果创建失败，尝试其他常见的发件箱名称
                            this.trySaveToAlternateSentFolders(messageContent, resolve, reject);
                            return;
                        }
                        // 创建成功后再次尝试打开并保存
                        this.saveToOpenedFolder(messageContent, folderName, resolve, reject);
                    });
                }
                else {
                    // 文件夹存在，直接保存
                    this.saveToOpenedFolder(messageContent, folderName, resolve, reject);
                }
            });
        });
    }
    saveToOpenedFolder(messageContent, folderName, resolve, reject) {
        this.imap.append(messageContent, { mailbox: folderName }, (err) => {
            if (err) {
                console.error(`[IMAP] Failed to save message to ${folderName}:`, err.message);
                reject(new Error(`Failed to save message to ${folderName}: ${err.message}`));
            }
            else {
                console.log(`[IMAP] Message successfully saved to ${folderName}`);
                resolve();
            }
        });
    }
    trySaveToAlternateSentFolders(messageContent, resolve, reject) {
        const alternateFolders = ['Sent', 'SENT', 'Sent Items', 'Sent Messages', '已发送'];
        let currentIndex = 0;
        const tryNext = () => {
            if (currentIndex >= alternateFolders.length) {
                console.warn('[IMAP] All sent folder attempts failed, message not saved to sent folder');
                resolve(); // 不抛出错误，因为邮件已经发送成功
                return;
            }
            const folderName = alternateFolders[currentIndex++];
            this.imap.openBox(folderName, false, (err) => {
                if (err) {
                    tryNext(); // 尝试下一个文件夹
                }
                else {
                    this.saveToOpenedFolder(messageContent, folderName, resolve, reject);
                }
            });
        };
        tryNext();
    }
}

class SMTPClient {
    transporter = null;
    config;
    constructor(config) {
        this.config = config;
    }
    async connect() {
        this.transporter = nodemailer.createTransport({
            host: this.config.host,
            port: this.config.port,
            secure: this.config.secure || false,
            auth: {
                user: this.config.username,
                pass: this.config.password,
            },
        });
        // 验证连接
        try {
            if (this.transporter) {
                await this.transporter.verify();
            }
        }
        catch (error) {
            throw new Error(`SMTP connection failed: ${error instanceof Error ? error.message : String(error)}`);
        }
    }
    async sendMail(options) {
        if (!this.transporter) {
            throw new Error('SMTP client not connected');
        }
        const mailOptions = {
            from: options.from || this.config.username,
            to: Array.isArray(options.to) ? options.to.join(', ') : options.to,
            cc: options.cc ? (Array.isArray(options.cc) ? options.cc.join(', ') : options.cc) : undefined,
            bcc: options.bcc ? (Array.isArray(options.bcc) ? options.bcc.join(', ') : options.bcc) : undefined,
            subject: options.subject,
            text: options.text,
            html: options.html,
            attachments: options.attachments,
        };
        try {
            const result = await this.transporter.sendMail(mailOptions);
            return {
                messageId: result.messageId,
                response: result.response,
                accepted: result.accepted || [],
                rejected: result.rejected || [],
            };
        }
        catch (error) {
            throw new Error(`Failed to send email: ${error instanceof Error ? error.message : String(error)}`);
        }
    }
    getCurrentUsername() {
        return this.config?.username || null;
    }
    isConnected() {
        return this.transporter !== null;
    }
    async disconnect() {
        if (this.transporter) {
            try {
                this.transporter.close();
                console.error('[SMTP] Disconnected successfully');
            }
            catch (error) {
                console.error('[SMTP] Error during disconnect:', error instanceof Error ? error.message : String(error));
                // 即使关闭时出错，我们仍然要清理引用
            }
            finally {
                this.transporter = null;
            }
        }
    }
}

function getRequiredEnvVar(name, defaultValue) {
    const value = process.env[name];
    if (!value) {
        throw new Error(`Missing required environment variable: ${name}. Please set this variable in your MCP server configuration.`);
    }
    return value;
}
function getRequiredBooleanEnvVar(name) {
    const value = process.env[name];
    if (!value) {
        throw new Error(`Missing required environment variable: ${name}. Please set this variable to 'true' or 'false' in your MCP server configuration.`);
    }
    if (value.toLowerCase() !== 'true' && value.toLowerCase() !== 'false') {
        throw new Error(`Invalid boolean value for environment variable ${name}: ${value}. Must be 'true' or 'false'.`);
    }
    return value.toLowerCase() === 'true';
}
function getRequiredNumberEnvVar(name) {
    const value = process.env[name];
    if (!value) {
        throw new Error(`Missing required environment variable: ${name}. Please set this variable to a valid number in your MCP server configuration.`);
    }
    const num = parseInt(value, 10);
    if (isNaN(num)) {
        throw new Error(`Invalid number value for environment variable ${name}: ${value}. Must be a valid number.`);
    }
    return num;
}
const EMAIL_CONFIG = {
    // IMAP配置（接收邮件）
    IMAP: {
        host: getRequiredEnvVar('IMAP_HOST'),
        port: getRequiredNumberEnvVar('IMAP_PORT'),
        username: getRequiredEnvVar('EMAIL_USER'),
        password: getRequiredEnvVar('EMAIL_PASS'),
        tls: getRequiredBooleanEnvVar('IMAP_SECURE')
    },
    // SMTP配置（发送邮件）
    SMTP: {
        host: getRequiredEnvVar('SMTP_HOST'),
        port: getRequiredNumberEnvVar('SMTP_PORT'),
        username: getRequiredEnvVar('EMAIL_USER'),
        password: getRequiredEnvVar('EMAIL_PASS'),
        secure: getRequiredBooleanEnvVar('SMTP_SECURE')
    }
};

// 常量定义
const COMMON_SENT_MAILBOX_NAMES = ['INBOX.Sent', 'Sent', 'SENT', 'Sent Items', 'Sent Messages', '已发送'];
const COMMON_MAILBOX_NAMES = ['INBOX', ...COMMON_SENT_MAILBOX_NAMES];
class MailMCPServer {
    server;
    imapClient = null;
    smtpClient = null;
    isInitializing = false;
    formatError(error, context) {
        return `${context}: ${error instanceof Error ? error.message : String(error)}`;
    }
    // 检测是否为仅日期格式（没有时间部分）
    isDateOnly(dateString) {
        // 匹配仅日期格式，如 "2025-08-19", "01-Jan-2025" 等
        // 不包含时间的格式（没有冒号、T、空格后跟数字等）
        const dateOnlyPatterns = [
            /^\d{4}-\d{2}-\d{2}$/, // 2025-08-19
            /^\d{2}-\w{3}-\d{4}$/, // 19-Aug-2025
            /^\w{3}\s+\d{1,2},?\s+\d{4}$/ // Aug 19, 2025 or Aug 19 2025
        ];
        return dateOnlyPatterns.some(pattern => pattern.test(dateString.trim()));
    }
    // 按日期范围过滤邮件
    filterMessagesByDateRange(messages, startDate, endDate) {
        if (!startDate && !endDate) {
            return messages;
        }
        let start = null;
        let end = null;
        // 解析开始日期
        if (startDate) {
            start = new Date(startDate);
            if (isNaN(start.getTime())) {
                console.error(`[Filter] Invalid start date format: ${startDate}, skipping start date filter`);
                start = null;
            }
            else {
                console.error(`[Filter] Start date parsed as: ${start.toISOString()}`);
            }
        }
        // 解析结束日期
        if (endDate) {
            end = new Date(endDate);
            if (isNaN(end.getTime())) {
                console.error(`[Filter] Invalid end date format: ${endDate}, skipping end date filter`);
                end = null;
            }
            else {
                // 如果endDate只是日期格式（没有时间部分），自动设置为当天的23:59:59
                if (this.isDateOnly(endDate)) {
                    end.setHours(23, 59, 59, 999);
                    console.error(`[Filter] End date adjusted to end of day: ${end.toISOString()}`);
                }
                else {
                    console.error(`[Filter] End date parsed as: ${end.toISOString()}`);
                }
            }
        }
        const originalCount = messages.length;
        const filtered = messages.filter(msg => {
            if (!msg.date)
                return true; // 如果没有日期信息，保留邮件
            const msgDate = new Date(msg.date);
            if (isNaN(msgDate.getTime()))
                return true; // 日期解析失败，保留邮件
            if (start && msgDate < start)
                return false;
            if (end && msgDate > end)
                return false;
            return true;
        });
        console.error(`[Filter] Date filtering: ${originalCount} -> ${filtered.length} messages`);
        return filtered;
    }
    // 在多个邮箱中搜索的辅助方法
    async searchInMultipleMailboxes(criteria, searchType, searchValue, startDate = '', endDate = '', limit) {
        const mailboxesToSearch = ['INBOX'];
        // 尝试添加发件箱
        let sentBoxFound = false;
        for (const sentName of COMMON_SENT_MAILBOX_NAMES) {
            try {
                await this.imapClient.openBox(sentName, true);
                mailboxesToSearch.push(sentName);
                sentBoxFound = true;
                break;
            }
            catch (error) {
                // 继续尝试下一个发件箱名称
                console.error(`[IMAP] Failed to open sent mailbox ${sentName}: ${error instanceof Error ? error.message : String(error)}`);
            }
        }
        const searchResults = {
            searchType: searchType,
            searchValue: searchValue,
            searchCriteria: criteria,
            mailboxesSearched: [],
            totalMatches: 0,
            messages: []
        };
        for (const mailboxName of mailboxesToSearch) {
            try {
                console.error(`[IMAP] Searching in mailbox: ${mailboxName}`);
                await this.imapClient.openBox(mailboxName, true);
                const uids = await this.imapClient.search(criteria);
                console.error(`[IMAP] Found ${uids.length} messages in ${mailboxName}`);
                // 获取邮件内容
                let filteredMessages = [];
                let filteredUIDs = [];
                if (uids.length > 0) {
                    // 应用数量限制
                    const limitedUIDs = limit ? uids.slice(0, limit) : uids;
                    console.error(`[IMAP] Auto-fetching content for ${limitedUIDs.length} messages from ${mailboxName}${limit ? ` (limited from ${uids.length})` : ''}`);
                    const messages = await this.imapClient.fetchMessages(limitedUIDs);
                    // 为每个邮件添加来源邮箱信息
                    let messagesWithMailbox = messages.map(msg => ({
                        ...msg,
                        sourceMailbox: mailboxName
                    }));
                    // 按日期过滤
                    if (startDate || endDate) {
                        messagesWithMailbox = this.filterMessagesByDateRange(messagesWithMailbox, startDate, endDate);
                    }
                    filteredMessages = messagesWithMailbox;
                    filteredUIDs = messagesWithMailbox.map(msg => msg.uid);
                    searchResults.messages.push(...filteredMessages);
                }
                // 使用过滤后的数据更新邮箱结果
                const mailboxResult = {
                    mailbox: mailboxName,
                    matchingUIDs: filteredUIDs,
                    messageCount: filteredMessages.length
                };
                searchResults.mailboxesSearched.push(mailboxResult);
            }
            catch (error) {
                console.error(`[IMAP] Error searching in ${mailboxName}:`, error);
                searchResults.mailboxesSearched.push({
                    mailbox: mailboxName,
                    error: `Failed to search: ${error instanceof Error ? error.message : String(error)}`,
                    matchingUIDs: [],
                    messageCount: 0
                });
            }
        }
        // 更新总计数为实际返回的消息数量（考虑日期过滤）
        searchResults.totalMatches = searchResults.messages.length;
        // 按时间降序排序（最新的邮件在前）
        searchResults.messages.sort((a, b) => {
            const dateA = new Date(a.date || 0);
            const dateB = new Date(b.date || 0);
            return dateB.getTime() - dateA.getTime(); // 降序：新邮件在前
        });
        // 生成搜索说明
        if (searchResults.totalMatches > 0) {
            let note = `Found and retrieved ${searchResults.totalMatches} messages across ${searchResults.mailboxesSearched.length} mailboxes`;
            if (startDate || endDate) {
                note += ` (filtered by date range)`;
            }
            searchResults.note = note;
        }
        else {
            searchResults.note = `No messages found in any of the searched mailboxes`;
        }
        if (!sentBoxFound) {
            searchResults.warning = 'Could not find sent mailbox - only searched INBOX';
        }
        return searchResults;
    }
    constructor() {
        // 验证配置
        this.validateConfig();
        this.server = new Server({
            name: 'mcp-mail',
            version: '1.0.0',
        }, {
            capabilities: {
                tools: {},
            },
        });
        this.setupToolHandlers();
        this.setupErrorHandling();
    }
    setupErrorHandling() {
        this.server.onerror = (error) => console.error('[MCP Error]', error);
        process.on('SIGINT', async () => {
            if (this.imapClient) {
                await this.imapClient.disconnect();
            }
            if (this.smtpClient) {
                await this.smtpClient.disconnect();
            }
            await this.server.close();
            process.exit(0);
        });
    }
    setupToolHandlers() {
        this.server.setRequestHandler(ListToolsRequestSchema, async () => {
            return {
                tools: [
                    // === 连接管理 ===
                    {
                        name: 'connect_all',
                        description: 'Connect to both IMAP and SMTP servers simultaneously',
                        inputSchema: {
                            type: 'object',
                            properties: {},
                        },
                    },
                    // === 邮箱浏览 ===
                    {
                        name: 'list_mailboxes',
                        description: 'List all available mailboxes (folders). Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {},
                        },
                    },
                    {
                        name: 'open_mailbox',
                        description: 'Open a specific mailbox (folder) and optionally retrieve sent mailbox info. Due to IMAP protocol limitations, only one mailbox stays open. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                mailboxName: {
                                    type: 'string',
                                    description: 'Name of the mailbox to open (default: INBOX)',
                                    default: 'INBOX'
                                },
                                readOnly: {
                                    type: 'boolean',
                                    description: 'Open mailbox in read-only mode (default: false)',
                                    default: false
                                },
                                openSent: {
                                    type: 'boolean',
                                    description: 'Also retrieve sent mailbox information (default: true)',
                                    default: true
                                }
                            },
                        },
                    },
                    // === 邮件搜索 ===
                    {
                        name: 'get_message_count',
                        description: 'Get the total number of messages in current mailbox. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {},
                        },
                    },
                    {
                        name: 'get_unseen_messages',
                        description: 'Get all unseen (unread) messages. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {},
                        },
                    },
                    {
                        name: 'get_recent_messages',
                        description: 'Get all recent messages. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {},
                        },
                    },
                    {
                        name: 'search_by_sender',
                        description: 'Search messages from a specific sender with optional date range. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                sender: {
                                    type: 'string',
                                    description: 'Email address of the sender to search for'
                                },
                                startDate: {
                                    type: 'string',
                                    description: 'Optional start date/time for filtering. Supports multiple formats: "2025-07-01", "2025-07-01 14:30:00", "01-Jul-2025", or ISO format. Leave empty to not filter by start date.'
                                },
                                endDate: {
                                    type: 'string',
                                    description: 'Optional end date/time for filtering. Supports multiple formats: "2025-08-01", "2025-08-01 23:59:59", "01-Aug-2025", or ISO format. Leave empty to not filter by end date.'
                                }
                            },
                            required: ['sender'],
                        },
                    },
                    {
                        name: 'search_by_subject',
                        description: 'Search messages by subject keywords with optional date range. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                subject: {
                                    type: 'string',
                                    description: 'Keywords to search in email subject'
                                },
                                startDate: {
                                    type: 'string',
                                    description: 'Optional start date/time for filtering. Supports multiple formats: "2025-07-01", "2025-07-01 14:30:00", "01-Jul-2025", or ISO format. Leave empty to not filter by start date.'
                                },
                                endDate: {
                                    type: 'string',
                                    description: 'Optional end date/time for filtering. Supports multiple formats: "2025-08-01", "2025-08-01 23:59:59", "01-Aug-2025", or ISO format. Leave empty to not filter by end date.'
                                }
                            },
                            required: ['subject'],
                        },
                    },
                    {
                        name: 'search_by_recipient',
                        description: 'Search messages sent to a specific recipient email address with optional date range. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                recipient: {
                                    type: 'string',
                                    description: 'Email address of the recipient to search for'
                                },
                                startDate: {
                                    type: 'string',
                                    description: 'Optional start date/time for filtering. Supports multiple formats: "2025-07-01", "2025-07-01 14:30:00", "01-Jul-2025", or ISO format. Leave empty to not filter by start date.'
                                },
                                endDate: {
                                    type: 'string',
                                    description: 'Optional end date/time for filtering. Supports multiple formats: "2025-08-01", "2025-08-01 23:59:59", "01-Aug-2025", or ISO format. Leave empty to not filter by end date.'
                                }
                            },
                            required: ['recipient'],
                        },
                    },
                    {
                        name: 'search_since_date',
                        description: 'Search messages from a specific date until now (not for date ranges). Use search_messages for complex date ranges.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                date: {
                                    type: 'string',
                                    description: 'Start date to search from (searches from this date to present). Formats: "April 20, 2010", "20-Apr-2010", or "2010-04-20"'
                                }
                            },
                            required: ['date'],
                        },
                    },
                    {
                        name: 'search_unread_from_sender',
                        description: 'Search unread messages from a specific sender with optional date range (demonstrates AND logic). Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                sender: {
                                    type: 'string',
                                    description: 'Email address of the sender'
                                },
                                startDate: {
                                    type: 'string',
                                    description: 'Optional start date/time for filtering. Supports multiple formats: "2025-07-01", "2025-07-01 14:30:00", "01-Jul-2025", or ISO format. Leave empty to not filter by start date.'
                                },
                                endDate: {
                                    type: 'string',
                                    description: 'Optional end date/time for filtering. Supports multiple formats: "2025-08-01", "2025-08-01 23:59:59", "01-Aug-2025", or ISO format. Leave empty to not filter by end date.'
                                }
                            },
                            required: ['sender'],
                        },
                    },
                    {
                        name: 'search_unreplied_from_sender',
                        description: 'Search unreplied messages from a specific sender with optional date range. Identifies messages that have not been replied to by checking for corresponding reply messages. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                sender: {
                                    type: 'string',
                                    description: 'Email address of the sender to search for unreplied messages'
                                },
                                startDate: {
                                    type: 'string',
                                    description: 'Optional start date/time for filtering. Supports multiple formats: "2025-07-01", "2025-07-01 14:30:00", "01-Jul-2025", or ISO format. Leave empty to not filter by start date.'
                                },
                                endDate: {
                                    type: 'string',
                                    description: 'Optional end date/time for filtering. Supports multiple formats: "2025-08-01", "2025-08-01 23:59:59", "01-Aug-2025", or ISO format. Leave empty to not filter by end date.'
                                },
                                limit: {
                                    type: 'number',
                                    description: 'Maximum number of messages to process from each search (default: 10, maximum: 200). Since unreplied emails are typically few, smaller limits are recommended.',
                                    default: 10
                                }
                            },
                            required: ['sender'],
                        },
                    },
                    {
                        name: 'search_by_body',
                        description: 'Search messages containing specific text in the body with optional date range. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                text: {
                                    type: 'string',
                                    description: 'Text to search for in message body'
                                },
                                startDate: {
                                    type: 'string',
                                    description: 'Optional start date/time for filtering. Supports multiple formats: "2025-07-01", "2025-07-01 14:30:00", "01-Jul-2025", or ISO format. Leave empty to not filter by start date.'
                                },
                                endDate: {
                                    type: 'string',
                                    description: 'Optional end date/time for filtering. Supports multiple formats: "2025-08-01", "2025-08-01 23:59:59", "01-Aug-2025", or ISO format. Leave empty to not filter by end date.'
                                }
                            },
                            required: ['text'],
                        },
                    },
                    {
                        name: 'search_with_keyword',
                        description: 'Search messages with specific keyword/flag with optional date range. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                keyword: {
                                    type: 'string',
                                    description: 'Keyword to search for'
                                },
                                startDate: {
                                    type: 'string',
                                    description: 'Optional start date/time for filtering. Supports multiple formats: "2025-07-01", "2025-07-01 14:30:00", "01-Jul-2025", or ISO format. Leave empty to not filter by start date.'
                                },
                                endDate: {
                                    type: 'string',
                                    description: 'Optional end date/time for filtering. Supports multiple formats: "2025-08-01", "2025-08-01 23:59:59", "01-Aug-2025", or ISO format. Leave empty to not filter by end date.'
                                }
                            },
                            required: ['keyword'],
                        },
                    },
                    // === 邮件读取 ===
                    {
                        name: 'get_messages',
                        description: 'Retrieve multiple messages by their UIDs. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                uids: {
                                    type: 'array',
                                    description: 'Array of message UIDs to retrieve',
                                    items: {
                                        type: 'number'
                                    }
                                },
                                markSeen: {
                                    type: 'boolean',
                                    description: 'Mark messages as seen when retrieving (default: false)',
                                    default: false
                                }
                            },
                            required: ['uids'],
                        },
                    },
                    {
                        name: 'get_message',
                        description: 'Retrieve a specific email message by UID. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                uid: {
                                    type: 'number',
                                    description: 'Message UID to retrieve',
                                },
                                markSeen: {
                                    type: 'boolean',
                                    description: 'Mark message as seen when retrieving (default: false)',
                                    default: false
                                }
                            },
                            required: ['uid'],
                        },
                    },
                    // === 邮件发送 ===
                    {
                        name: 'send_email',
                        description: 'Send an email via SMTP. Auto-connects to SMTP server if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                to: {
                                    type: 'string',
                                    description: 'Recipient email address(es), comma-separated',
                                },
                                subject: {
                                    type: 'string',
                                    description: 'Email subject',
                                },
                                text: {
                                    type: 'string',
                                    description: 'Plain text email body',
                                },
                                html: {
                                    type: 'string',
                                    description: 'HTML email body (optional)',
                                },
                                cc: {
                                    type: 'string',
                                    description: 'CC recipients, comma-separated (optional)',
                                },
                                bcc: {
                                    type: 'string',
                                    description: 'BCC recipients, comma-separated (optional)',
                                },
                            },
                            required: ['to', 'subject'],
                        },
                    },
                    {
                        name: 'reply_to_email',
                        description: 'Reply to a specific email by UID. Automatically sets reply headers, adds Re: prefix, and includes original message. Auto-connects to both IMAP and SMTP if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                originalUid: {
                                    type: 'number',
                                    description: 'UID of the original message to reply to',
                                },
                                text: {
                                    type: 'string',
                                    description: 'Reply message text',
                                },
                                html: {
                                    type: 'string',
                                    description: 'Reply message HTML (optional)',
                                },
                                replyToAll: {
                                    type: 'boolean',
                                    description: 'Reply to all recipients instead of just sender (default: false)',
                                    default: false
                                },
                                includeOriginal: {
                                    type: 'boolean',
                                    description: 'Include original message in reply (default: true)',
                                    default: true
                                },
                            },
                            required: ['originalUid'],
                        },
                    },
                    // === 邮件管理 ===
                    {
                        name: 'delete_message',
                        description: 'Delete a specific email message by UID. Auto-connects if not already connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {
                                uid: {
                                    type: 'number',
                                    description: 'Message UID to delete',
                                },
                            },
                            required: ['uid'],
                        },
                    },
                    // === 连接管理 ===
                    {
                        name: 'get_connection_status',
                        description: 'Check the current connection status of both IMAP and SMTP servers.',
                        inputSchema: {
                            type: 'object',
                            properties: {},
                        },
                    },
                    {
                        name: 'disconnect_all',
                        description: 'Disconnect from both IMAP and SMTP servers. Only disconnects if currently connected.',
                        inputSchema: {
                            type: 'object',
                            properties: {},
                        },
                    },
                ],
            };
        });
        this.server.setRequestHandler(CallToolRequestSchema, async (request) => {
            const { name, arguments: args } = request.params;
            try {
                switch (name) {
                    case 'open_mailbox':
                        return await this.handleOpenMailbox(args || {});
                    case 'list_mailboxes':
                        return await this.handleListMailboxes();
                    case 'search_by_sender':
                        return await this.handleSearchBySender(args || {});
                    case 'search_by_subject':
                        return await this.handleSearchBySubject(args);
                    case 'search_by_recipient':
                        return await this.handleSearchByRecipient(args);
                    case 'search_since_date':
                        return await this.handleSearchSinceDate(args);
                    case 'search_unread_from_sender':
                        return await this.handleSearchUnreadFromSender(args);
                    case 'search_unreplied_from_sender':
                        return await this.handleSearchUnrepliedFromSender(args);
                    case 'search_by_body':
                        return await this.handleSearchByBody(args);
                    case 'search_with_keyword':
                        return await this.handleSearchWithKeyword(args);
                    case 'get_messages':
                        return await this.handleGetMessages(args);
                    case 'get_message':
                        return await this.handleGetMessage(args);
                    case 'delete_message':
                        return await this.handleDeleteMessage(args);
                    case 'get_message_count':
                        return await this.handleGetMessageCount();
                    case 'get_unseen_messages':
                        return await this.handleGetUnseenMessages();
                    case 'get_recent_messages':
                        return await this.handleGetRecentMessages();
                    case 'get_connection_status':
                        return await this.handleGetConnectionStatus();
                    case 'send_email':
                        return await this.handleSendEmail(args);
                    case 'reply_to_email':
                        return await this.handleReplyToEmail(args);
                    case 'connect_all':
                        return await this.handleConnectAll();
                    case 'disconnect_all':
                        return await this.handleDisconnectAll();
                    default:
                        throw new Error(`Unknown tool: ${name}`);
                }
            }
            catch (error) {
                return {
                    content: [
                        {
                            type: 'text',
                            text: `Error: ${error instanceof Error ? error.message : String(error)}`,
                        },
                    ],
                };
            }
        });
    }
    async ensureIMAPConnection() {
        if (this.imapClient && this.imapClient.isConnected()) {
            return;
        }
        if (this.isInitializing) {
            // 等待当前的初始化完成
            while (this.isInitializing) {
                await new Promise(resolve => setTimeout(resolve, 100));
            }
            return;
        }
        this.isInitializing = true;
        try {
            const config = EMAIL_CONFIG.IMAP;
            console.error(`[IMAP] Auto-connecting to ${config.host}:${config.port}`);
            this.imapClient = new IMAPClient(config);
            await this.imapClient.connect();
            console.error('[IMAP] Auto-connection successful');
        }
        finally {
            this.isInitializing = false;
        }
    }
    async ensureSMTPConnection() {
        if (this.smtpClient) {
            return;
        }
        const config = EMAIL_CONFIG.SMTP;
        console.error(`[SMTP] Auto-connecting to ${config.host}:${config.port}`);
        this.smtpClient = new SMTPClient(config);
        await this.smtpClient.connect();
        console.error('[SMTP] Auto-connection successful');
    }
    async ensureRequiredConnections(requireIMAP = false, requireSMTP = false) {
        if (requireIMAP) {
            await this.ensureIMAPConnection();
        }
        if (requireSMTP) {
            await this.ensureSMTPConnection();
        }
    }
    async handleOpenMailbox(args) {
        await this.ensureRequiredConnections(true, false);
        const mailboxName = args.mailboxName || 'INBOX';
        const readOnly = args.readOnly || false;
        const openSent = args.openSent !== false; // 默认同时获取发件箱信息
        try {
            const results = {};
            // 打开主邮箱（默认为收件箱）
            const mailboxInfo = await this.imapClient.openBox(mailboxName, readOnly);
            results[mailboxName] = mailboxInfo;
            results.currentlyOpen = mailboxName;
            // 如果开启了获取发件箱信息的选项，并且主邮箱不是发件箱
            if (openSent && mailboxName !== 'INBOX.Sent' && mailboxName !== 'Sent' && mailboxName !== 'SENT') {
                try {
                    // 获取发件箱信息，常见的发件箱名称（优先使用INBOX.Sent）
                    const sentBoxNames = ['INBOX.Sent', 'Sent', 'SENT', 'Sent Items', 'Sent Messages', '已发送'];
                    let sentFound = false;
                    for (const sentName of sentBoxNames) {
                        try {
                            // 临时打开发件箱获取信息
                            const sentInfo = await this.imapClient.openBox(sentName, true); // 只读模式
                            results[sentName] = sentInfo;
                            sentFound = true;
                            // 重新打开主邮箱
                            await this.imapClient.openBox(mailboxName, readOnly);
                            results.currentlyOpen = mailboxName;
                            results.note = `Retrieved info from both ${mailboxName} and ${sentName}. Currently open: ${mailboxName}`;
                            break;
                        }
                        catch (sentError) {
                            // 继续尝试下一个发件箱名称
                            console.error(`[IMAP] Failed to open sent mailbox ${sentName}: ${sentError instanceof Error ? sentError.message : String(sentError)}`);
                        }
                    }
                    if (!sentFound) {
                        results.sentBoxWarning = 'Could not find any sent mailbox';
                    }
                }
                catch (sentError) {
                    results.sentBoxError = `Failed to access sent mailbox: ${sentError instanceof Error ? sentError.message : String(sentError)}`;
                }
            }
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(results, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to open mailbox'));
        }
    }
    async handleListMailboxes() {
        await this.ensureRequiredConnections(true, false);
        try {
            const boxes = await this.imapClient.getBoxes();
            // 处理循环引用，创建一个简化的邮箱列表
            const processMailbox = (box, path = '', visited = new Set()) => {
                if (visited.has(box)) {
                    return { name: path, circular: true };
                }
                visited.add(box);
                const result = {
                    name: path,
                    attribs: box.attribs || [],
                    delimiter: box.delimiter || '.',
                    selectable: !box.attribs?.includes('\\Noselect')
                };
                if (box.children && Object.keys(box.children).length > 0) {
                    result.children = {};
                    for (const [childName, childBox] of Object.entries(box.children)) {
                        const childPath = path ? `${path}${box.delimiter || '.'}${childName}` : childName;
                        result.children[childName] = processMailbox(childBox, childPath, new Set(visited));
                    }
                }
                visited.delete(box);
                return result;
            };
            const processedBoxes = {};
            for (const [boxName, boxData] of Object.entries(boxes)) {
                processedBoxes[boxName] = processMailbox(boxData, boxName);
            }
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(processedBoxes, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to list mailboxes'));
        }
    }
    async handleSearchBySender(args) {
        await this.ensureRequiredConnections(true, false);
        const sender = args.sender;
        const startDate = args.startDate || '';
        const endDate = args.endDate || '';
        if (!sender) {
            throw new Error('sender parameter is required');
        }
        try {
            // 正确的node-imap FROM搜索语法
            const criteria = ['FROM', sender];
            console.error(`[IMAP] Searching messages from sender across all mailboxes:`, sender);
            // 使用多邮箱搜索，带日期过滤
            const result = await this.searchInMultipleMailboxes(criteria, 'By Sender', sender, startDate, endDate);
            result.sender = sender; // 保持向后兼容
            if (startDate)
                result.startDate = startDate;
            if (endDate)
                result.endDate = endDate;
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search by sender failed'));
        }
    }
    async handleSearchBySubject(args) {
        await this.ensureRequiredConnections(true, false);
        const subject = args.subject;
        const startDate = args.startDate || '';
        const endDate = args.endDate || '';
        if (!subject) {
            throw new Error('subject parameter is required');
        }
        try {
            // 根据文档，SUBJECT是直接的字符串搜索类型
            const criteria = ['SUBJECT', subject];
            console.error(`[IMAP] Searching messages with subject across all mailboxes:`, subject);
            // 使用多邮箱搜索，带日期过滤
            const result = await this.searchInMultipleMailboxes(criteria, 'By Subject', subject, startDate, endDate);
            result.subjectKeywords = subject; // 保持向后兼容
            if (startDate)
                result.startDate = startDate;
            if (endDate)
                result.endDate = endDate;
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search by subject failed'));
        }
    }
    async handleSearchByRecipient(args) {
        await this.ensureRequiredConnections(true, false);
        const recipient = args.recipient;
        const startDate = args.startDate || '';
        const endDate = args.endDate || '';
        if (!recipient) {
            throw new Error('recipient parameter is required');
        }
        try {
            // 使用IMAP TO搜索条件查找发送给指定收件人的邮件
            const criteria = ['TO', recipient];
            console.error(`[IMAP] Searching messages to recipient across all mailboxes:`, recipient);
            // 使用多邮箱搜索，带日期过滤
            const result = await this.searchInMultipleMailboxes(criteria, 'By Recipient', recipient, startDate, endDate);
            result.recipient = recipient; // 保持向后兼容
            if (startDate)
                result.startDate = startDate;
            if (endDate)
                result.endDate = endDate;
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search by recipient failed'));
        }
    }
    async handleSearchSinceDate(args) {
        await this.ensureRequiredConnections(true, false);
        const date = args.date;
        if (!date) {
            throw new Error('date parameter is required');
        }
        try {
            // 正确的node-imap SINCE搜索语法
            const criteria = ['SINCE', date];
            console.error(`[IMAP] Searching messages since date across all mailboxes:`, date);
            // 使用多邮箱搜索
            const result = await this.searchInMultipleMailboxes(criteria, 'Since Date', date);
            result.sinceDate = date; // 保持向后兼容
            result.note = 'Date format should be like "April 20, 2010" or "20-Apr-2010". Searched across multiple mailboxes.';
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search since date failed'));
        }
    }
    async handleSearchUnreadFromSender(args) {
        await this.ensureRequiredConnections(true, false);
        const sender = args.sender;
        const startDate = args.startDate || '';
        const endDate = args.endDate || '';
        if (!sender) {
            throw new Error('sender parameter is required');
        }
        try {
            // 根据文档，默认所有条件都是AND组合
            // 所以这会搜索既是UNSEEN又是FROM sender的邮件
            const criteria = ['UNSEEN', ['FROM', sender]];
            console.error(`[IMAP] Searching unread messages from sender across all mailboxes:`, sender);
            // 使用多邮箱搜索，带日期过滤
            const result = await this.searchInMultipleMailboxes(criteria, 'Unread messages from specific sender', sender, startDate, endDate);
            result.sender = sender; // 保持向后兼容
            if (startDate)
                result.startDate = startDate;
            if (endDate)
                result.endDate = endDate;
            result.note = 'By default, all criteria are ANDed together - finds messages that are BOTH unread AND from the specified sender. Searched across multiple mailboxes.';
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search unread from sender failed'));
        }
    }
    async handleSearchUnrepliedFromSender(args) {
        await this.ensureRequiredConnections(true, false);
        const sender = args.sender;
        const startDate = args.startDate || '';
        const endDate = args.endDate || '';
        const limit = Math.min(Math.max(args.limit || 10, 1), 200); // 限制在1-200之间
        if (!sender) {
            throw new Error('sender parameter is required');
        }
        try {
            console.error(`[IMAP] Searching unreplied messages from sender: ${sender}`);
            // 1. 获取来自发件人的邮件（收到的邮件）
            const fromSenderResult = await this.searchInMultipleMailboxes(['FROM', sender], 'From Sender', sender, startDate, endDate, limit);
            // 2. 获取发给该发件人的邮件（已发送的邮件）
            const toSenderResult = await this.searchInMultipleMailboxes(['TO', sender], 'To Sender', sender, startDate, endDate, limit);
            console.error(`[IMAP] Found ${fromSenderResult.messages.length} messages from sender, ${toSenderResult.messages.length} messages to sender`);
            // 如果消息太多，提供警告并限制处理数量
            if (fromSenderResult.messages.length > limit) {
                console.error(`[IMAP] Warning: Found ${fromSenderResult.messages.length} messages from sender, processing only the latest ${limit}`);
                fromSenderResult.messages = fromSenderResult.messages
                    .sort((a, b) => new Date(b.date).getTime() - new Date(a.date).getTime())
                    .slice(0, limit);
            }
            // 3. 使用改进的算法检测未回复邮件
            const unrepliedMessages = this.detectUnrepliedMessagesAdvanced(fromSenderResult.messages, toSenderResult.messages, sender, limit // 完全按用户设置，不设上限
            );
            console.error(`[IMAP] Found ${unrepliedMessages.length} unreplied messages using advanced detection`);
            // 4. 构建结果
            const result = {
                searchType: 'Unreplied messages from sender (Advanced)',
                searchValue: sender,
                searchCriteria: ['FROM', sender],
                mailboxesSearched: fromSenderResult.mailboxesSearched,
                totalMatches: unrepliedMessages.length,
                messages: unrepliedMessages,
                sender: sender,
                note: `Found ${unrepliedMessages.length} unreplied messages from ${sender} using advanced thread-aware detection.${limit < 200 ? ` (limited to ${limit} messages per search)` : ''}`
            };
            if (startDate)
                result.startDate = startDate;
            if (endDate)
                result.endDate = endDate;
            if (startDate || endDate) {
                result.note += ' (filtered by date range)';
            }
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search unreplied from sender failed'));
        }
    }
    async handleSearchByBody(args) {
        await this.ensureRequiredConnections(true, false);
        const text = args.text;
        const startDate = args.startDate || '';
        const endDate = args.endDate || '';
        if (!text) {
            throw new Error('text parameter is required');
        }
        try {
            const criteria = ['BODY', text];
            console.error(`[IMAP] Searching messages with body text across all mailboxes:`, text);
            // 使用多邮箱搜索，带日期过滤
            const result = await this.searchInMultipleMailboxes(criteria, 'By Body Text', text, startDate, endDate);
            result.bodyText = text; // 保持向后兼容
            if (startDate)
                result.startDate = startDate;
            if (endDate)
                result.endDate = endDate;
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search by body failed'));
        }
    }
    async handleSearchWithKeyword(args) {
        await this.ensureRequiredConnections(true, false);
        const keyword = args.keyword;
        const startDate = args.startDate || '';
        const endDate = args.endDate || '';
        if (!keyword) {
            throw new Error('keyword parameter is required');
        }
        try {
            const criteria = ['KEYWORD', keyword];
            console.error(`[IMAP] Searching messages with keyword across all mailboxes:`, keyword);
            // 使用多邮箱搜索，带日期过滤
            const result = await this.searchInMultipleMailboxes(criteria, 'With Keyword', keyword, startDate, endDate);
            result.keyword = keyword; // 保持向后兼容
            if (startDate)
                result.startDate = startDate;
            if (endDate)
                result.endDate = endDate;
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(result, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Search with keyword failed'));
        }
    }
    async handleGetMessages(args) {
        await this.ensureRequiredConnections(true, false);
        const uids = args.uids;
        if (!Array.isArray(uids)) {
            throw new Error('uids must be an array of numbers');
        }
        const markSeen = args.markSeen || false;
        try {
            // 首先尝试在当前邮箱中获取所有邮件
            let messages = [];
            let foundUIDs = new Set();
            // 如果当前有打开的邮箱，先尝试在当前邮箱中查找
            if (this.imapClient.getCurrentBox()) {
                try {
                    const currentBoxMessages = await this.imapClient.fetchMessages(uids, { markSeen });
                    messages.push(...currentBoxMessages);
                    // 记录已找到的UID
                    currentBoxMessages.forEach(msg => foundUIDs.add(msg.uid));
                }
                catch (error) {
                    console.error(`[GetMessages] Failed to fetch from current mailbox: ${error instanceof Error ? error.message : String(error)}`);
                }
            }
            // 找出还未找到的UID
            const remainingUIDs = uids.filter(uid => !foundUIDs.has(uid));
            // 如果还有未找到的邮件，在其他常见邮箱中搜索
            if (remainingUIDs.length > 0) {
                for (const mailboxName of COMMON_MAILBOX_NAMES) {
                    if (remainingUIDs.length === 0)
                        break; // 如果都找到了就退出
                    try {
                        await this.imapClient.openBox(mailboxName, true);
                        const mailboxMessages = await this.imapClient.fetchMessages(remainingUIDs, { markSeen });
                        if (mailboxMessages.length > 0) {
                            messages.push(...mailboxMessages);
                            // 更新已找到的UID列表
                            mailboxMessages.forEach(msg => {
                                foundUIDs.add(msg.uid);
                                const index = remainingUIDs.indexOf(msg.uid);
                                if (index > -1) {
                                    remainingUIDs.splice(index, 1);
                                }
                            });
                            console.log(`[GetMessages] Found ${mailboxMessages.length} messages in mailbox: ${mailboxName}`);
                        }
                    }
                    catch (error) {
                        console.error(`[GetMessages] Failed to search in ${mailboxName}: ${error instanceof Error ? error.message : String(error)}`);
                    }
                }
            }
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(messages, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to get messages'));
        }
    }
    async handleGetMessage(args) {
        await this.ensureRequiredConnections(true, false);
        const uid = args.uid;
        if (typeof uid !== 'number') {
            throw new Error('uid must be a number');
        }
        const markSeen = args.markSeen || false;
        try {
            // 使用现有的多邮箱查找功能
            const message = await this.findMessageInMultipleMailboxes(uid);
            if (!message) {
                throw new Error(`Message with UID ${uid} not found in any mailbox`);
            }
            // 如果需要标记为已读，重新获取并标记
            if (markSeen) {
                try {
                    const markedMessages = await this.imapClient.fetchMessages([uid], { markSeen: true });
                    if (markedMessages.length > 0) {
                        return {
                            content: [
                                {
                                    type: 'text',
                                    text: JSON.stringify(markedMessages[0], null, 2),
                                },
                            ],
                        };
                    }
                }
                catch (error) {
                    // 如果标记失败，返回原始消息
                    console.error(`[GetMessage] Failed to mark message as seen: ${error instanceof Error ? error.message : String(error)}`);
                }
            }
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(message, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to get message'));
        }
    }
    async handleDeleteMessage(args) {
        await this.ensureRequiredConnections(true, false);
        const uid = args.uid;
        if (typeof uid !== 'number') {
            throw new Error('uid must be a number');
        }
        try {
            await this.imapClient.deleteMessage(uid);
            return {
                content: [
                    {
                        type: 'text',
                        text: `Message with UID ${uid} deleted successfully`,
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to delete message'));
        }
    }
    async handleGetMessageCount() {
        await this.ensureRequiredConnections(true, false);
        try {
            const count = await this.imapClient.getMessageCount();
            return {
                content: [
                    {
                        type: 'text',
                        text: `Total messages: ${count}`,
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to get message count'));
        }
    }
    async handleGetUnseenMessages() {
        await this.ensureRequiredConnections(true, false);
        try {
            const messages = await this.imapClient.getUnseenMessages();
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(messages, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to get unseen messages'));
        }
    }
    async handleGetRecentMessages() {
        await this.ensureRequiredConnections(true, false);
        try {
            const messages = await this.imapClient.getRecentMessages();
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(messages, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to get recent messages'));
        }
    }
    async handleGetConnectionStatus() {
        const status = {
            timestamp: new Date().toLocaleString('zh-CN', {
                timeZone: 'Asia/Shanghai',
                year: 'numeric',
                month: '2-digit',
                day: '2-digit',
                hour: '2-digit',
                minute: '2-digit',
                second: '2-digit'
            }),
            connections: {
                imap: {
                    connected: false,
                    currentBox: null,
                    serverInfo: `${EMAIL_CONFIG.IMAP.host}:${EMAIL_CONFIG.IMAP.port}`,
                    username: EMAIL_CONFIG.IMAP.username,
                    tls: EMAIL_CONFIG.IMAP.tls,
                    status: 'Not connected'
                },
                smtp: {
                    connected: false,
                    serverInfo: `${EMAIL_CONFIG.SMTP.host}:${EMAIL_CONFIG.SMTP.port}`,
                    username: EMAIL_CONFIG.SMTP.username,
                    secure: EMAIL_CONFIG.SMTP.secure,
                    status: 'Not connected'
                }
            }
        };
        // 检查IMAP连接状态
        if (this.imapClient) {
            status.connections.imap.connected = this.imapClient.isConnected();
            status.connections.imap.currentBox = this.imapClient.getCurrentBox();
            if (status.connections.imap.connected) {
                status.connections.imap.status = status.connections.imap.currentBox
                    ? `Connected - Current mailbox: ${status.connections.imap.currentBox}`
                    : 'Connected - No mailbox open';
            }
            else {
                status.connections.imap.status = 'Connection lost or failed';
            }
        }
        // 检查SMTP连接状态
        if (this.smtpClient) {
            status.connections.smtp.connected = true; // SMTP连接一旦创建就认为是连接状态
            status.connections.smtp.status = 'Connected and ready';
        }
        return {
            content: [
                {
                    type: 'text',
                    text: JSON.stringify(status, null, 2),
                },
            ],
        };
    }
    async handleSendEmail(args) {
        await this.ensureRequiredConnections(false, true);
        const emailOptions = {
            to: args.to.split(',').map((email) => email.trim()),
            subject: args.subject,
            text: args.text,
            html: args.html,
            cc: args.cc ? args.cc.split(',').map((email) => email.trim()) : undefined,
            bcc: args.bcc ? args.bcc.split(',').map((email) => email.trim()) : undefined,
        };
        if (!emailOptions.text && !emailOptions.html) {
            throw new Error('Either text or html content is required');
        }
        try {
            const result = await this.smtpClient.sendMail(emailOptions);
            // 尝试保存已发送邮件到发件箱
            await this.saveSentMessage(emailOptions, result.messageId);
            const responseWithSentInfo = {
                ...result,
                sentFolderSaved: true,
                note: 'Email sent successfully and saved to sent folder'
            };
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(responseWithSentInfo, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to send email'));
        }
    }
    async handleReplyToEmail(args) {
        await this.ensureRequiredConnections(true, true);
        const originalUid = args.originalUid;
        const replyText = args.text;
        const replyHtml = args.html;
        const replyToAll = args.replyToAll || false;
        const includeOriginal = args.includeOriginal !== false; // 默认为true
        if (typeof originalUid !== 'number') {
            throw new Error('originalUid must be a number');
        }
        try {
            // 确保邮箱连接并查找原始邮件
            await this.ensureMailboxOpen();
            console.error(`[Reply] Fetching original message with UID: ${originalUid}`);
            const originalMessage = await this.findMessageInMultipleMailboxes(originalUid);
            if (!originalMessage) {
                throw new Error(`Original message with UID ${originalUid} not found in any mailbox`);
            }
            // 提取发件人信息
            const originalFrom = this.extractEmailFromAddress(originalMessage.from);
            if (!originalFrom) {
                throw new Error('Could not extract sender email from original message');
            }
            // 构建收件人列表
            let toRecipients = [originalFrom];
            let ccRecipients = [];
            if (replyToAll) {
                // 回复全部：包含原始邮件的所有收件人
                const originalTo = this.extractEmailsFromAddressField(originalMessage.to);
                const originalCc = this.extractEmailsFromAddressField(originalMessage.cc);
                // 合并所有收件人，去重并排除自己的邮箱
                const allRecipients = [...originalTo, ...originalCc];
                const filteredRecipients = allRecipients.filter(email => email !== EMAIL_CONFIG.IMAP.username && email !== originalFrom);
                if (filteredRecipients.length > 0) {
                    ccRecipients = filteredRecipients;
                }
            }
            // 构建主题（添加Re:前缀）
            const subject = `Re: ${originalMessage.subject || ''}`;
            // 构建回复内容
            let finalText = replyText;
            let finalHtml = replyHtml;
            if (includeOriginal && originalMessage) {
                const originalDate = originalMessage.date ? new Date(originalMessage.date).toLocaleString() : 'Unknown Date';
                const originalFromDisplay = originalMessage.from || 'Unknown Sender';
                // 构建引用的原始邮件文本
                const quotedText = this.buildQuotedText(originalMessage.text || '', originalDate, originalFromDisplay);
                finalText = `${replyText}\n\n${quotedText}`;
                // 如果有HTML内容，也构建HTML格式的引用
                if (replyHtml || originalMessage.html) {
                    const quotedHtml = this.buildQuotedHtml(originalMessage.html || originalMessage.text || '', originalDate, originalFromDisplay);
                    finalHtml = `${replyHtml || this.textToHtml(replyText)}<br><br>${quotedHtml}`;
                }
            }
            // 构建邮件选项
            const emailOptions = {
                to: toRecipients,
                cc: ccRecipients.length > 0 ? ccRecipients : undefined,
                subject: subject,
                text: finalText,
                html: finalHtml,
            };
            // 发送回复邮件
            console.error(`[Reply] Sending reply to: ${toRecipients.join(', ')}${ccRecipients.length > 0 ? ` (CC: ${ccRecipients.join(', ')})` : ''}`);
            const result = await this.smtpClient.sendMail(emailOptions);
            // 尝试保存已发送的回复邮件到发件箱
            await this.saveSentMessage(emailOptions, result.messageId);
            const replyInfo = {
                originalUid: originalUid,
                originalFrom: originalFrom,
                originalSubject: originalMessage.subject,
                replyToAll: replyToAll,
                includeOriginal: includeOriginal,
                recipients: {
                    to: toRecipients,
                    cc: ccRecipients.length > 0 ? ccRecipients : undefined
                }
            };
            const responseData = {
                ...result,
                replyInfo,
                sentFolderSaved: true,
                note: 'Reply sent successfully and saved to sent folder'
            };
            return {
                content: [
                    {
                        type: 'text',
                        text: JSON.stringify(responseData, null, 2),
                    },
                ],
            };
        }
        catch (error) {
            throw new Error(this.formatError(error, 'Failed to reply to email'));
        }
    }
    // 辅助方法：从地址字段提取邮箱地址
    extractEmailFromAddress(addressField) {
        if (!addressField)
            return null;
        if (Array.isArray(addressField) && addressField.length > 0) {
            return addressField[0].address || addressField[0];
        }
        if (typeof addressField === 'string') {
            // 提取 "Name <email@domain.com>" 格式中的邮箱
            const match = addressField.match(/<([^>]+)>/) || addressField.match(/([^\s<>]+@[^\s<>]+)/);
            return match ? match[1] : addressField;
        }
        return addressField.address || null;
    }
    // 辅助方法：从地址字段提取多个邮箱地址
    extractEmailsFromAddressField(addressField) {
        if (!addressField)
            return [];
        if (Array.isArray(addressField)) {
            return addressField.map(addr => addr.address || addr).filter(Boolean);
        }
        if (typeof addressField === 'string') {
            // 简单分割逗号分隔的邮箱
            return addressField.split(',').map(email => {
                const match = email.trim().match(/<([^>]+)>/) || email.trim().match(/([^\s<>]+@[^\s<>]+)/);
                return match ? match[1] : email.trim();
            }).filter(Boolean);
        }
        const extracted = this.extractEmailFromAddress(addressField);
        return extracted ? [extracted] : [];
    }
    // 辅助方法：清理主题中的Re:前缀，用于匹配回复关系
    cleanReplySubject(subject) {
        if (!subject)
            return '';
        // 移除各种形式的回复前缀（Re:, RE:, 回复:等）和多个空格
        return subject.replace(/^(re:|RE:|回复:|答复:)\s*/i, '').trim();
    }
    /**
     * 改进的未回复邮件检测算法
     * 考虑时间顺序和会话线程，而不仅仅依赖主题匹配
     */
    detectUnrepliedMessagesAdvanced(fromSenderMessages, toSenderMessages, senderEmail, maxUnreplied) {
        const unrepliedMessages = [];
        // 按时间排序邮件
        const sortedFromSender = [...fromSenderMessages].sort((a, b) => new Date(a.date).getTime() - new Date(b.date).getTime());
        const sortedToSender = [...toSenderMessages].sort((a, b) => new Date(a.date).getTime() - new Date(b.date).getTime());
        console.error(`[IMAP] Analyzing ${sortedFromSender.length} messages from sender and ${sortedToSender.length} messages to sender`);
        // 为避免超时，限制处理数量并显示进度
        const maxProcessMessages = Math.min(sortedFromSender.length, 100);
        const messagesToProcess = sortedFromSender.slice(0, maxProcessMessages);
        if (maxProcessMessages < sortedFromSender.length) {
            console.error(`[IMAP] Performance optimization: Processing latest ${maxProcessMessages} messages out of ${sortedFromSender.length} total`);
        }
        for (let i = 0; i < messagesToProcess.length; i++) {
            const fromMessage = messagesToProcess[i];
            const isReplied = this.isMessageReplied(fromMessage, sortedToSender, senderEmail);
            if (!isReplied) {
                unrepliedMessages.push(fromMessage);
                console.error(`[IMAP] Message UID ${fromMessage.uid} (${fromMessage.subject}) marked as unreplied`);
                // 如果已经找到足够多的未回复邮件，可以提前退出
                if (maxUnreplied && unrepliedMessages.length >= maxUnreplied) {
                    console.error(`[IMAP] Early termination: Found ${unrepliedMessages.length} unreplied messages (limit: ${maxUnreplied}), stopping further analysis for performance`);
                    break;
                }
            }
            else {
                console.error(`[IMAP] Message UID ${fromMessage.uid} (${fromMessage.subject}) has been replied`);
            }
        }
        return unrepliedMessages;
    }
    /**
     * 判断一封邮件是否已被回复
     * 使用多重检测策略：时间顺序 + 主题匹配 + 会话线程
     */
    isMessageReplied(originalMessage, sentMessages, senderEmail) {
        const originalDate = new Date(originalMessage.date);
        const originalSubject = this.cleanReplySubject(originalMessage.subject || '').toLowerCase();
        // 策略1: 精确主题匹配 + 时间顺序
        // 查找在原邮件之后发送的、主题匹配的回复
        const exactSubjectReplies = sentMessages.filter(sentMsg => {
            const sentDate = new Date(sentMsg.date);
            const sentSubject = this.cleanReplySubject(sentMsg.subject || '').toLowerCase();
            return sentDate > originalDate &&
                sentSubject === originalSubject &&
                sentSubject.length > 0; // 确保主题不为空
        });
        if (exactSubjectReplies.length > 0) {
            console.error(`[IMAP] Found exact subject match reply for "${originalSubject}"`);
            return true;
        }
        // 策略2: 会话线程检测
        // 检查是否有回复邮件的主题包含原邮件主题（处理嵌套回复）
        if (originalSubject.length > 3) { // 只对有意义的主题进行检测
            const threadReplies = sentMessages.filter(sentMsg => {
                const sentDate = new Date(sentMsg.date);
                const sentSubject = this.cleanReplySubject(sentMsg.subject || '').toLowerCase();
                return sentDate > originalDate &&
                    sentSubject.includes(originalSubject) &&
                    sentSubject !== originalSubject; // 避免重复计算
            });
            if (threadReplies.length > 0) {
                console.error(`[IMAP] Found thread-based reply for "${originalSubject}"`);
                return true;
            }
        }
        // 策略3: 时间窗口内的相关回复检测
        // 在原邮件后的合理时间窗口内（如7天），查找可能的回复
        const timeWindowMs = 7 * 24 * 60 * 60 * 1000; // 7天
        const windowEnd = new Date(originalDate.getTime() + timeWindowMs);
        const timeWindowReplies = sentMessages.filter(sentMsg => {
            const sentDate = new Date(sentMsg.date);
            return sentDate > originalDate &&
                sentDate <= windowEnd &&
                this.isLikelyReplyByContent(originalMessage, sentMsg);
        });
        if (timeWindowReplies.length > 0) {
            console.error(`[IMAP] Found time-window based reply for "${originalSubject}"`);
            return true;
        }
        return false;
    }
    /**
     * 基于内容相似性判断是否为回复
     * 这是一个简化的实现，可以根据需要进一步优化
     */
    isLikelyReplyByContent(originalMessage, potentialReply) {
        const originalSubject = this.cleanReplySubject(originalMessage.subject || '').toLowerCase();
        const replySubject = this.cleanReplySubject(potentialReply.subject || '').toLowerCase();
        // 如果主题完全相同
        if (originalSubject === replySubject && originalSubject.length > 0) {
            return true;
        }
        // 如果回复主题包含原主题的关键词（长度大于5的情况下）
        if (originalSubject.length > 5 && replySubject.includes(originalSubject)) {
            return true;
        }
        // 检查是否有共同的关键词（简化实现）
        const originalWords = originalSubject.split(/\s+/).filter(word => word.length > 3);
        const replyWords = replySubject.split(/\s+/).filter(word => word.length > 3);
        if (originalWords.length > 0 && replyWords.length > 0) {
            const commonWords = originalWords.filter(word => replyWords.includes(word));
            // 如果有超过一半的关键词匹配，认为可能是回复
            return commonWords.length >= Math.min(2, Math.ceil(originalWords.length / 2));
        }
        return false;
    }
    // 辅助方法：构建文本格式的引用内容
    buildQuotedText(originalText, date, from) {
        const lines = originalText.split('\n').map(line => `> ${line}`);
        return `On ${date}, ${from} wrote:\n${lines.join('\n')}`;
    }
    // 辅助方法：构建HTML格式的引用内容
    buildQuotedHtml(originalContent, date, from) {
        const quotedContent = originalContent.replace(/\n/g, '<br>');
        return `<div style="border-left: 3px solid #ccc; padding-left: 10px; margin-left: 10px; color: #666;">
      <p><strong>On ${date}, ${from} wrote:</strong></p>
      <div>${quotedContent}</div>
    </div>`;
    }
    // 辅助方法：将纯文本转换为HTML
    textToHtml(text) {
        return text.replace(/\n/g, '<br>').replace(/  /g, '&nbsp;&nbsp;');
    }
    // 通用方法：在多个邮箱中查找邮件
    async findMessageInMultipleMailboxes(uid) {
        // 如果当前有打开的邮箱，先尝试在当前邮箱中查找
        if (this.imapClient.getCurrentBox()) {
            try {
                return await this.imapClient.getMessage(uid);
            }
            catch (error) {
                console.error(`[Search] Message not found in current mailbox: ${error instanceof Error ? error.message : String(error)}`);
            }
        }
        // 在常见邮箱中搜索
        for (const mailboxName of COMMON_MAILBOX_NAMES) {
            try {
                await this.imapClient.openBox(mailboxName, true);
                const message = await this.imapClient.getMessage(uid);
                console.error(`[Search] Found message in mailbox: ${mailboxName}`);
                return message;
            }
            catch (error) {
                console.error(`[Search] Message not found in ${mailboxName}: ${error instanceof Error ? error.message : String(error)}`);
            }
        }
        return null;
    }
    // 通用方法：确保邮箱已打开
    async ensureMailboxOpen(defaultMailbox = 'INBOX') {
        if (!this.imapClient.getCurrentBox()) {
            console.error(`[IMAP] No mailbox currently open, opening ${defaultMailbox}`);
            await this.imapClient.openBox(defaultMailbox, true);
        }
    }
    async handleConnectAll() {
        const results = [];
        // 连接IMAP
        try {
            if (this.imapClient && this.imapClient.isConnected()) {
                // 检查当前连接的用户是否与配置的用户一致
                const currentUser = this.imapClient.getCurrentUsername();
                const configUser = EMAIL_CONFIG.IMAP.username;
                if (currentUser !== configUser) {
                    console.error(`[IMAP] User mismatch: current=${currentUser}, config=${configUser}, reconnecting...`);
                    await this.imapClient.disconnect();
                    await this.ensureIMAPConnection();
                    results.push('✅ IMAP: Reconnected with correct user');
                }
                else {
                    results.push('ℹ️ IMAP: Already connected');
                }
            }
            else {
                await this.ensureIMAPConnection();
                results.push('✅ IMAP: Connected successfully');
            }
        }
        catch (error) {
            results.push(`❌ IMAP: Connection failed - ${error instanceof Error ? error.message : String(error)}`);
        }
        // 连接SMTP
        try {
            if (this.smtpClient && this.smtpClient.isConnected()) {
                // 检查当前连接的用户是否与配置的用户一致
                const currentUser = this.smtpClient.getCurrentUsername();
                const configUser = EMAIL_CONFIG.SMTP.username;
                if (currentUser !== configUser) {
                    console.error(`[SMTP] User mismatch: current=${currentUser}, config=${configUser}, reconnecting...`);
                    await this.smtpClient.disconnect();
                    await this.ensureSMTPConnection();
                    results.push('✅ SMTP: Reconnected with correct user');
                }
                else {
                    results.push('ℹ️ SMTP: Already connected');
                }
            }
            else {
                await this.ensureSMTPConnection();
                results.push('✅ SMTP: Connected successfully');
            }
        }
        catch (error) {
            results.push(`❌ SMTP: Connection failed - ${error instanceof Error ? error.message : String(error)}`);
        }
        return {
            content: [
                {
                    type: 'text',
                    text: results.join('\n'),
                },
            ],
        };
    }
    async handleDisconnectAll() {
        const results = [];
        // 断开IMAP连接
        if (this.imapClient) {
            try {
                await this.imapClient.disconnect();
                this.imapClient = null;
                results.push('✅ IMAP: Disconnected successfully');
            }
            catch (error) {
                results.push(`❌ IMAP: Disconnect failed - ${error instanceof Error ? error.message : String(error)}`);
            }
        }
        else {
            results.push('ℹ️ IMAP: Not connected');
        }
        // 断开SMTP连接
        if (this.smtpClient) {
            try {
                await this.smtpClient.disconnect();
                this.smtpClient = null;
                results.push('✅ SMTP: Disconnected successfully');
            }
            catch (error) {
                results.push(`❌ SMTP: Disconnect failed - ${error instanceof Error ? error.message : String(error)}`);
            }
        }
        else {
            results.push('ℹ️ SMTP: Not connected');
        }
        return {
            content: [
                {
                    type: 'text',
                    text: results.join('\n'),
                },
            ],
        };
    }
    validateConfig() {
        try {
            console.error('=== MCP Mail Server Configuration ===');
            console.error(`IMAP: ${EMAIL_CONFIG.IMAP.host}:${EMAIL_CONFIG.IMAP.port} (TLS: ${EMAIL_CONFIG.IMAP.tls})`);
            console.error(`SMTP: ${EMAIL_CONFIG.SMTP.host}:${EMAIL_CONFIG.SMTP.port} (Secure: ${EMAIL_CONFIG.SMTP.secure})`);
            console.error(`User: ${EMAIL_CONFIG.IMAP.username}`);
            console.error('Password: [CONFIGURED]');
            console.error('Configuration loaded successfully');
        }
        catch (error) {
            console.error('Configuration error:', error instanceof Error ? error.message : String(error));
            console.error('Please ensure all required environment variables are set in your MCP server configuration.');
            throw error;
        }
    }
    // 构建邮件的原始格式用于保存到IMAP文件夹
    buildRawEmailMessage(emailOptions, messageId) {
        const now = new Date();
        const dateString = now.toUTCString();
        // 生成 Message-ID
        const msgId = messageId || `<${Date.now()}.${Math.random().toString(36)}@${EMAIL_CONFIG.IMAP.host}>`;
        let rawMessage = '';
        rawMessage += `Message-ID: ${msgId}\r\n`;
        rawMessage += `Date: ${dateString}\r\n`;
        rawMessage += `From: ${EMAIL_CONFIG.IMAP.username}\r\n`;
        rawMessage += `To: ${Array.isArray(emailOptions.to) ? emailOptions.to.join(', ') : emailOptions.to}\r\n`;
        if (emailOptions.cc) {
            rawMessage += `Cc: ${Array.isArray(emailOptions.cc) ? emailOptions.cc.join(', ') : emailOptions.cc}\r\n`;
        }
        if (emailOptions.bcc) {
            rawMessage += `Bcc: ${Array.isArray(emailOptions.bcc) ? emailOptions.bcc.join(', ') : emailOptions.bcc}\r\n`;
        }
        rawMessage += `Subject: ${emailOptions.subject}\r\n`;
        rawMessage += `MIME-Version: 1.0\r\n`;
        // 如果有HTML和文本内容，使用multipart
        if (emailOptions.html && emailOptions.text) {
            const boundary = `----=_Part_${Date.now()}_${Math.random().toString(36)}`;
            rawMessage += `Content-Type: multipart/alternative; boundary="${boundary}"\r\n\r\n`;
            rawMessage += `--${boundary}\r\n`;
            rawMessage += `Content-Type: text/plain; charset=utf-8\r\n`;
            rawMessage += `Content-Transfer-Encoding: 8bit\r\n\r\n`;
            rawMessage += `${emailOptions.text}\r\n\r\n`;
            rawMessage += `--${boundary}\r\n`;
            rawMessage += `Content-Type: text/html; charset=utf-8\r\n`;
            rawMessage += `Content-Transfer-Encoding: 8bit\r\n\r\n`;
            rawMessage += `${emailOptions.html}\r\n\r\n`;
            rawMessage += `--${boundary}--\r\n`;
        }
        else if (emailOptions.html) {
            rawMessage += `Content-Type: text/html; charset=utf-8\r\n`;
            rawMessage += `Content-Transfer-Encoding: 8bit\r\n\r\n`;
            rawMessage += `${emailOptions.html}\r\n`;
        }
        else {
            rawMessage += `Content-Type: text/plain; charset=utf-8\r\n`;
            rawMessage += `Content-Transfer-Encoding: 8bit\r\n\r\n`;
            rawMessage += `${emailOptions.text || ''}\r\n`;
        }
        return rawMessage;
    }
    // 保存已发送邮件到发件箱
    async saveSentMessage(emailOptions, messageId) {
        try {
            await this.ensureRequiredConnections(true, false);
            const rawMessage = this.buildRawEmailMessage(emailOptions, messageId);
            await this.imapClient.saveMessageToFolder(rawMessage);
            console.error('[Email] Message saved to sent folder successfully');
        }
        catch (error) {
            console.error('[Email] Failed to save message to sent folder:', error instanceof Error ? error.message : String(error));
            // 不抛出错误，因为邮件发送成功是主要目标
        }
    }
    async run() {
        const transport = new StdioServerTransport();
        await this.server.connect(transport);
        console.error('MCP Mail server running on stdio');
    }
}
const server = new MailMCPServer();
server.run().catch(console.error);
