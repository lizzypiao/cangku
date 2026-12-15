#include <mach-o/dyld.h>
#include <stdio.h>
#include <limits.h>
#include <libgen.h>
#include <stdlib.h>
#include <string.h>
#include <unistd.h>

/*
 * 原生 macOS .app 启动入口源码（编译命令：clang -arch arm64 -arch x86_64 -O2 scripts/launcher.c -o 双击启动进销存.app/Contents/MacOS/launcher）
 * 作用：提供独立签名的 Mach-O 宿主以适配 macOS 外接硬盘可移除宗卷 TCC 权限，并启动同目录 双击启动体验台.command。
 */
int main(void) {
    char exe_path[PATH_MAX];
    uint32_t size = sizeof(exe_path);
    if (_NSGetExecutablePath(exe_path, &size) != 0) {
        return 1;
    }
    char real_exe[PATH_MAX];
    if (!realpath(exe_path, real_exe)) {
        return 1;
    }
    char *macos_dir = dirname(real_exe);
    char macos_copy[PATH_MAX];
    strncpy(macos_copy, macos_dir, sizeof(macos_copy) - 1);
    char *contents_dir = dirname(macos_copy);
    char contents_copy[PATH_MAX];
    strncpy(contents_copy, contents_dir, sizeof(contents_copy) - 1);
    char *app_dir = dirname(contents_copy);
    char app_copy[PATH_MAX];
    strncpy(app_copy, app_dir, sizeof(app_copy) - 1);
    char *project_root = dirname(app_copy);

    char cmd_script[PATH_MAX];
    snprintf(cmd_script, sizeof(cmd_script), "%s/双击启动体验台.command", project_root);
    if (chdir(project_root) != 0) {
        return 1;
    }
    execl("/bin/zsh", "/bin/zsh", cmd_script, (char *)NULL);
    return 1;
}
