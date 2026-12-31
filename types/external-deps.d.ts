/**
 * 跨仓库消费的 @openliri 领域实现通过 tarball 引入；MCP Server 仅以动态
 * import 调用这些工具，typecheck 阶段对实现细节做外部声明隔离。
 * 运行时解析由 vendor 包与根 overrides 负责。
 */
declare module '@openliri/tool-office/*';
declare module '@openliri/tool-media/*';
declare module '@openliri/office/*';
