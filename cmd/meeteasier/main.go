package main

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"log/slog"
	"net/http"
	"os"
	"os/signal"
	"strings"
	"syscall"
	"time"

	"github.com/spf13/cobra"
	"github.com/spf13/viper"

	"github.com/probits-as/meeteasier/internal/calendar"
	"github.com/probits-as/meeteasier/internal/config"
	"github.com/probits-as/meeteasier/internal/i18n"
	"github.com/probits-as/meeteasier/internal/model"
	"github.com/probits-as/meeteasier/internal/server"
	"github.com/probits-as/meeteasier/internal/store"
)

var (
	version = "dev"
	commit  = "none"
	date    = "unknown"
)

var logLevelVar = new(slog.LevelVar)

func main() {
	rootCmd := newRootCmd()
	if err := rootCmd.Execute(); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
}

func newRootCmd() *cobra.Command {
	rootCmd := &cobra.Command{
		Use:     "meeteasier",
		Short:   "MeetEasier multi-tenant conference room display server",
		Version: fmt.Sprintf("%s (commit %s, built %s)", version, commit, date),
		RunE:    runServe,
	}

	rootCmd.PersistentFlags().StringP("config", "c", "", "Path to configuration file (yaml, json, toml, env)")
	rootCmd.PersistentFlags().String("lang", "en", "Default interface language (en, nb, or loaded custom locale code)")
	rootCmd.PersistentFlags().String("locales-dir", "/app/locales", "Directory scanned for external *.json locale packs")
	rootCmd.PersistentFlags().String("db-path", "./data/meeteasier.db", "Path to SQLite database file")
	rootCmd.PersistentFlags().String("log-level", "info", "Logging level (debug, info, warn, error)")
	rootCmd.PersistentFlags().String("log-format", "text", "Log output format (text, json)")
	_ = viper.BindPFlag("config_file", rootCmd.PersistentFlags().Lookup("config"))
	_ = viper.BindPFlag("language", rootCmd.PersistentFlags().Lookup("lang"))
	_ = viper.BindPFlag("locales_dir", rootCmd.PersistentFlags().Lookup("locales-dir"))
	_ = viper.BindPFlag("db_path", rootCmd.PersistentFlags().Lookup("db-path"))
	_ = viper.BindPFlag("log_level", rootCmd.PersistentFlags().Lookup("log-level"))
	_ = viper.BindPFlag("log_format", rootCmd.PersistentFlags().Lookup("log-format"))

	serveCmd := &cobra.Command{
		Use:   "serve",
		Short: "Start the MeetEasier HTTP server",
		RunE:  runServe,
	}
	serveCmd.Flags().IntP("port", "p", 8080, "Port to listen on")
	serveCmd.Flags().String("host", "0.0.0.0", "Host interface to bind")
	serveCmd.Flags().String("static-dir", "static", "Static files directory")
	serveCmd.Flags().Int("poll-interval", 60, "Default calendar polling interval in seconds")
	serveCmd.Flags().String("bootstrap-file", "", "Path (or comma-separated paths) to JSON theme bundle(s) to import at startup")
	serveCmd.Flags().String("bootstrap-dir", "/app/bootstrap", "Directory scanned for *.json theme bundles at startup")
	_ = viper.BindPFlag("port", serveCmd.Flags().Lookup("port"))
	_ = viper.BindPFlag("host", serveCmd.Flags().Lookup("host"))
	_ = viper.BindPFlag("static_dir", serveCmd.Flags().Lookup("static-dir"))
	_ = viper.BindPFlag("poll_interval", serveCmd.Flags().Lookup("poll-interval"))
	_ = viper.BindPFlag("bootstrap_theme_file", serveCmd.Flags().Lookup("bootstrap-file"))
	_ = viper.BindPFlag("bootstrap_dir", serveCmd.Flags().Lookup("bootstrap-dir"))

	var importSlug string
	var importDefault bool
	importCmd := &cobra.Command{
		Use:   "import <file.json>",
		Short: "Import or update a tenant and theme from a JSON bundle",
		Args:  cobra.ExactArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			cfg, err := config.LoadWithError()
			if err != nil {
				return err
			}
			setupLogger(cfg.LogLevel, cfg.LogFormat)

			raw, err := os.ReadFile(args[0])
			if err != nil {
				return fmt.Errorf("read bundle file: %w", err)
			}
			var bundle model.ThemeBundle
			if err := json.Unmarshal(raw, &bundle); err != nil {
				return fmt.Errorf("parse JSON bundle: %w", err)
			}
			if strings.TrimSpace(importSlug) != "" {
				bundle.Slug = strings.TrimSpace(importSlug)
			}
			if cmd.Flags().Changed("default") {
				bundle.IsDefault = &importDefault
			}

			ctx, cancel := context.WithTimeout(context.Background(), 15*time.Second)
			defer cancel()

			st, err := store.Open(ctx, cfg)
			if err != nil {
				return fmt.Errorf("open store: %w", err)
			}
			defer st.Close()

			t, created, err := st.UpsertTenantFromBundle(ctx, cfg, bundle)
			if err != nil {
				return fmt.Errorf("import bundle: %w", err)
			}
			slog.Info("Imported tenant bundle",
				"slug", t.Slug,
				"name", t.Name,
				"created", created,
				"is_default", t.IsDefault,
				"provider", t.ProviderType,
			)
			return nil
		},
	}
	importCmd.Flags().StringVar(&importSlug, "slug", "", "Override target tenant slug from JSON bundle")
	importCmd.Flags().BoolVar(&importDefault, "default", false, "Set imported tenant as default tenant")

	var exportOut string
	exportCmd := &cobra.Command{
		Use:   "export <slug>",
		Short: "Export a tenant theme and assets as a portable JSON bundle",
		Args:  cobra.ExactArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			cfg, err := config.LoadWithError()
			if err != nil {
				return err
			}
			setupLogger(cfg.LogLevel, cfg.LogFormat)

			ctx, cancel := context.WithTimeout(context.Background(), 15*time.Second)
			defer cancel()

			st, err := store.Open(ctx, cfg)
			if err != nil {
				return fmt.Errorf("open store: %w", err)
			}
			defer st.Close()

			t, err := st.GetTenantBySlug(ctx, args[0])
			if err != nil {
				return fmt.Errorf("get tenant %q: %w", args[0], err)
			}
			bundle, err := st.BuildThemeBundle(ctx, t)
			if err != nil {
				return fmt.Errorf("build theme bundle: %w", err)
			}

			out := os.Stdout
			if strings.TrimSpace(exportOut) != "" {
				f, err := os.Create(exportOut)
				if err != nil {
					return fmt.Errorf("create output file: %w", err)
				}
				defer f.Close()
				out = f
			}

			enc := json.NewEncoder(out)
			enc.SetIndent("", "  ")
			return enc.Encode(bundle)
		},
	}
	exportCmd.Flags().StringVarP(&exportOut, "output", "o", "", "Write JSON bundle to file instead of stdout")

	adminCmd := &cobra.Command{
		Use:   "admin",
		Short: "Manage MeetEasier admin accounts",
	}

	var resetUser, resetPass string
	resetPwCmd := &cobra.Command{
		Use:   "reset-password",
		Short: "Reset or create an admin user password",
		RunE: func(cmd *cobra.Command, args []string) error {
			cfg, err := config.LoadWithError()
			if err != nil {
				return err
			}
			setupLogger(cfg.LogLevel, cfg.LogFormat)

			ctx, cancel := context.WithTimeout(context.Background(), 10*time.Second)
			defer cancel()

			st, err := store.Open(ctx, cfg)
			if err != nil {
				return err
			}
			defer st.Close()

			if resetUser == "" {
				resetUser = cfg.AdminUsername
			}
			if err := st.UpdateAdminPassword(ctx, resetUser, resetPass); err != nil {
				return err
			}
			slog.Info("Admin password updated", "username", resetUser)
			return nil
		},
	}
	resetPwCmd.Flags().StringVarP(&resetUser, "username", "u", "admin", "Admin username")
	resetPwCmd.Flags().StringVarP(&resetPass, "password", "p", "", "New password (min 6 chars)")
	_ = resetPwCmd.MarkFlagRequired("password")

	healthcheckCmd := &cobra.Command{
		Use:   "healthcheck",
		Short: "Verify the running MeetEasier server readiness endpoint (/readyz)",
		RunE: func(cmd *cobra.Command, args []string) error {
			cfg, err := config.LoadWithError()
			if err != nil {
				return err
			}
			client := &http.Client{Timeout: 3 * time.Second}
			target := fmt.Sprintf("http://127.0.0.1:%d/readyz", cfg.Port)
			resp, err := client.Get(target)
			if err != nil {
				return fmt.Errorf("healthcheck failed: %w", err)
			}
			defer resp.Body.Close()
			if resp.StatusCode != http.StatusOK {
				return fmt.Errorf("healthcheck returned status %d", resp.StatusCode)
			}
			return nil
		},
	}

	i18nCmd := &cobra.Command{
		Use:   "i18n",
		Short: "Export and validate external language pack JSON files",
	}

	var tplBase, tplOut string
	exportTplCmd := &cobra.Command{
		Use:   "export-template",
		Short: "Export a complete JSON translation template for creating a custom language pack",
		RunE: func(cmd *cobra.Command, args []string) error {
			tpl := i18n.ExportTemplate(tplBase)
			out := os.Stdout
			if strings.TrimSpace(tplOut) != "" {
				f, err := os.Create(tplOut)
				if err != nil {
					return fmt.Errorf("create output file: %w", err)
				}
				defer f.Close()
				out = f
			}
			enc := json.NewEncoder(out)
			enc.SetIndent("", "  ")
			return enc.Encode(tpl)
		},
	}
	exportTplCmd.Flags().StringVar(&tplBase, "base", "en", "Base language for reference strings (en or nb)")
	exportTplCmd.Flags().StringVarP(&tplOut, "output", "o", "", "Write template JSON to file instead of stdout")

	validateLocaleCmd := &cobra.Command{
		Use:   "validate <locale.json>",
		Short: "Validate an external language pack JSON file for missing keys, unknown keys, and printf placeholders",
		Args:  cobra.ExactArgs(1),
		RunE: func(cmd *cobra.Command, args []string) error {
			raw, err := os.ReadFile(args[0])
			if err != nil {
				return fmt.Errorf("read locale file: %w", err)
			}
			_, report, err := i18n.ParseLocaleBytes(raw, args[0])
			if err != nil {
				return fmt.Errorf("validation failed: %w", err)
			}
			fmt.Printf("Locale: %s (%s)\n", report.Name, report.Code)
			fmt.Printf("Translated keys: %d / %d\n", report.TranslatedKeys, report.TotalKeys)
			for _, w := range report.Warnings {
				fmt.Printf("WARNING: %s\n", w)
			}
			if len(report.MissingKeys) > 0 {
				fmt.Printf("Missing keys (%d, will fall back to English): %s\n", len(report.MissingKeys), strings.Join(report.MissingKeys, ", "))
			}
			if len(report.UnknownKeys) > 0 {
				fmt.Printf("Unknown keys (%d, ignored): %s\n", len(report.UnknownKeys), strings.Join(report.UnknownKeys, ", "))
			}
			if len(report.InvalidFormatKeys) > 0 {
				fmt.Printf("Invalid format placeholders (%d, will fall back to English):\n", len(report.InvalidFormatKeys))
				for _, m := range report.InvalidFormatKeys {
					fmt.Printf("  - %s: expected %v, got %v\n", m.Key, m.Expected, m.Got)
				}
				return fmt.Errorf("locale %q has %d invalid format placeholder(s)", report.Code, len(report.InvalidFormatKeys))
			}
			fmt.Println("Validation passed.")
			return nil
		},
	}
	i18nCmd.AddCommand(exportTplCmd, validateLocaleCmd)

	adminCmd.AddCommand(resetPwCmd)
	rootCmd.AddCommand(serveCmd, importCmd, exportCmd, adminCmd, i18nCmd, healthcheckCmd)
	return rootCmd
}

func runServe(cmd *cobra.Command, args []string) error {
	cfg, err := config.LoadWithError()
	if err != nil {
		return err
	}
	setupLogger(cfg.LogLevel, cfg.LogFormat)

	if _, err := i18n.LoadLocalesDir(cfg.LocalesDir); err != nil {
		slog.Warn("Failed to load external locale packs", "dir", cfg.LocalesDir, "error", err)
	}

	ctx, stop := signal.NotifyContext(context.Background(), syscall.SIGINT, syscall.SIGTERM)
	defer stop()

	st, err := store.Open(ctx, cfg)
	if err != nil {
		return fmt.Errorf("open store: %w", err)
	}
	defer st.Close()

	sessionSecret, err := st.GetOrCreateSessionSecret(ctx, cfg.SessionSecret)
	if err != nil {
		return fmt.Errorf("session secret: %w", err)
	}

	calMgr := calendar.NewManager(st, calendar.NewMSGraphProvider(), calendar.NewMockProvider())
	go calMgr.Start(ctx)

	srv := server.New(st, calMgr, sessionSecret, cfg.AdminAPIToken, cfg.StaticDir).
		WithDefaultConfig(cfg).
		SetBuildInfo(version, commit)

	watching := config.Watch(func(next config.AppConfig) {
		setupLogger(next.LogLevel, next.LogFormat)
		if next.LanguageExplicit {
			_ = st.SetAppLanguage(context.Background(), next.Language)
		}
		srv.UpdateRuntimeConfig(next)
		slog.Info("Configuration reloaded",
			"config_file", next.ConfigFile,
			"log_level", next.LogLevel,
			"log_format", next.LogFormat,
			"language", next.Language,
		)
	})

	httpSrv := &http.Server{
		Addr:              cfg.ListenAddr(),
		Handler:           srv.Router(),
		ReadHeaderTimeout: 10 * time.Second,
	}

	errCh := make(chan error, 1)
	go func() {
		slog.Info("Starting MeetEasier server",
			"version", version,
			"addr", cfg.ListenAddr(),
			"db_path", cfg.DBPath,
			"static_dir", cfg.StaticDir,
			"config_file", cfg.ConfigFile,
			"config_hot_reload", watching,
		)
		if err := httpSrv.ListenAndServe(); err != nil && !errors.Is(err, http.ErrServerClosed) {
			errCh <- err
		}
		close(errCh)
	}()

	select {
	case err := <-errCh:
		return err
	case <-ctx.Done():
		slog.Info("Shutting down MeetEasier server...")
	}

	shutdownCtx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	defer cancel()
	if err := httpSrv.Shutdown(shutdownCtx); err != nil {
		return fmt.Errorf("graceful shutdown: %w", err)
	}
	slog.Info("Server stopped cleanly")
	return nil
}

func setupLogger(levelStr, formatStr string) {
	setLogLevel(levelStr)
	opts := &slog.HandlerOptions{
		Level: logLevelVar,
	}
	var handler slog.Handler
	if strings.EqualFold(strings.TrimSpace(formatStr), "json") {
		handler = slog.NewJSONHandler(os.Stdout, opts)
	} else {
		handler = slog.NewTextHandler(os.Stdout, opts)
	}
	slog.SetDefault(slog.New(handler))
}

func setLogLevel(levelStr string) {
	switch strings.ToLower(strings.TrimSpace(levelStr)) {
	case "debug":
		logLevelVar.Set(slog.LevelDebug)
	case "warn", "warning":
		logLevelVar.Set(slog.LevelWarn)
	case "error":
		logLevelVar.Set(slog.LevelError)
	default:
		logLevelVar.Set(slog.LevelInfo)
	}
}

