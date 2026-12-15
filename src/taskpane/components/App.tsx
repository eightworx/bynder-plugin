/* global localStorage */
import * as React from "react";
import {
  Button,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Spinner,
  Title3,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  BynderAsset,
  BynderConnection,
  TokenCredentials,
  clearToken,
  fetchCollectionAssets,
  loadToken,
  saveToken,
  tokenConnection,
} from "../../services/bynder";
import { AppConfig, cleanDomain } from "../../services/config";
import { getAccessToken, isSignedIn, signIn, signOut } from "../../services/oauth";
import { insertImageFromUrl } from "../../services/insertImage";

const PAGE_SIZE = 24;

const useStyles = makeStyles({
  root: { padding: tokens.spacingHorizontalM, display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
  row: { display: "flex", gap: tokens.spacingHorizontalS, alignItems: "flex-end" },
  grid: { display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(100px, 1fr))", gap: tokens.spacingHorizontalS },
  tile: {
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    padding: 0,
    background: "none",
    cursor: "pointer",
    overflow: "hidden",
    aspectRatio: "1 / 1",
    ":hover": { backgroundColor: tokens.colorNeutralBackground1Hover },
    ":disabled": { opacity: 0.5, cursor: "progress" },
  },
  img: { width: "100%", height: "100%", objectFit: "cover", display: "block" },
});

const App: React.FC<{ title: string; appConfig: AppConfig }> = ({ title, appConfig }) => {
  const styles = useStyles();
  const mode = appConfig.authMode;
  const [creds, setCreds] = React.useState<TokenCredentials | null>(loadToken());
  const [signedIn, setSignedIn] = React.useState(isSignedIn());
  const [domain, setDomain] = React.useState(creds?.domain ?? appConfig.bynderDomain);
  const [token, setToken] = React.useState(creds?.token ?? "");
  const [collectionId, setCollectionId] = React.useState(localStorage.getItem("bynder-collection") ?? "");
  const [assets, setAssets] = React.useState<BynderAsset[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [page, setPage] = React.useState(1);
  const [hasMore, setHasMore] = React.useState(false);
  const [insertingId, setInsertingId] = React.useState<string | null>(null);
  const [error, setError] = React.useState<string | null>(null);
  const [info, setInfo] = React.useState<string | null>(null);

  const connection = (): BynderConnection | null => {
    if (mode === "proxy") return { baseUrl: appConfig.proxyUrl, getAuthHeader: async () => undefined };
    if (mode === "oauth") {
      return signedIn
        ? { baseUrl: `https://${cleanDomain(appConfig.bynderDomain)}`, getAuthHeader: async () => `Bearer ${await getAccessToken(appConfig)}` }
        : null;
    }
    return creds ? tokenConnection(creds) : null;
  };

  const load = async (nextPage = 1) => {
    const conn = connection();
    if (!conn) return;
    setError(null);
    setInfo(null);
    setLoading(true);
    try {
      localStorage.setItem("bynder-collection", collectionId);
      const result = await fetchCollectionAssets(conn, collectionId, nextPage, PAGE_SIZE);
      setAssets((prev) => (nextPage === 1 ? result.assets : [...prev, ...result.assets]));
      setPage(nextPage);
      setHasMore(result.hasMore);
      if (nextPage === 1 && result.assets.length === 0) setInfo("Ingen bilder funnet i denne samlingen.");
    } catch (e) {
      setError((e as Error).message);
      if (mode === "oauth") setSignedIn(isSignedIn());
    } finally {
      setLoading(false);
    }
  };

  const insert = async (asset: BynderAsset) => {
    setError(null);
    setInfo(null);
    setInsertingId(asset.id);
    try {
      await insertImageFromUrl(asset.imageUrl);
      setInfo(`Satt inn «${asset.name}».`);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setInsertingId(null);
    }
  };

  if (mode === "proxy" && !appConfig.proxyUrl) {
    return (
      <div className={styles.root}>
        <Title3>{title}</Title3>
        <MessageBar intent="error">
          <MessageBarBody>Konfigurasjonsfeil: proxyUrl mangler i config.json.</MessageBarBody>
        </MessageBar>
      </div>
    );
  }

  if (mode === "oauth" && !signedIn) {
    return (
      <div className={styles.root}>
        <Title3>{title}</Title3>
        {error && (
          <MessageBar intent="error">
            <MessageBarBody>{error}</MessageBarBody>
          </MessageBar>
        )}
        <Button
          appearance="primary"
          onClick={async () => {
            setError(null);
            try {
              await signIn(appConfig);
              setSignedIn(true);
            } catch (e) {
              setError((e as Error).message);
            }
          }}
        >
          Logg inn med Bynder
        </Button>
      </div>
    );
  }

  if (mode === "token" && !creds) {
    return (
      <div className={styles.root}>
        <Title3>{title}</Title3>
        <Field label="Bynder-domene (f.eks. firma.bynder.com)">
          <Input value={domain} onChange={(_, d) => setDomain(d.value)} />
        </Field>
        <Field label="Permanent Token">
          <Input type="password" value={token} onChange={(_, d) => setToken(d.value)} />
        </Field>
        <Button
          appearance="primary"
          disabled={!domain.trim() || !token.trim()}
          onClick={() => {
            const c = { domain: domain.trim(), token: token.trim() };
            saveToken(c);
            setCreds(c);
          }}
        >
          Lagre
        </Button>
      </div>
    );
  }

  return (
    <div className={styles.root}>
      <Title3>{title}</Title3>
      <div className={styles.row}>
        <Field label="Collection-ID" style={{ flex: 1 }}>
          <Input value={collectionId} onChange={(_, d) => setCollectionId(d.value)} />
        </Field>
        <Button appearance="primary" disabled={!collectionId.trim() || loading} onClick={() => load(1)}>
          Hent
        </Button>
      </div>
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {info && (
        <MessageBar intent="success">
          <MessageBarBody>{info}</MessageBarBody>
        </MessageBar>
      )}
      {loading && <Spinner label="Henter bilder…" />}
      <div className={styles.grid}>
        {assets.map((a) => (
          <button
            key={a.id}
            className={styles.tile}
            title={a.name}
            disabled={insertingId !== null}
            onClick={() => insert(a)}
          >
            <img className={styles.img} src={a.thumbnailUrl} alt={a.name} />
          </button>
        ))}
      </div>
      {hasMore && !loading && (
        <Button onClick={() => load(page + 1)}>Last flere</Button>
      )}
      {mode !== "proxy" && (
        <Button
          appearance="subtle"
          onClick={() => {
            if (mode === "oauth") {
              signOut();
              setSignedIn(false);
            } else {
              clearToken();
              setCreds(null);
            }
            setAssets([]);
            setHasMore(false);
          }}
        >
          {mode === "oauth" ? "Logg ut" : "Bytt token / domene"}
        </Button>
      )}
    </div>
  );
};

export default App;
