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
  BynderConfig,
  clearConfig,
  fetchCollectionAssets,
  loadConfig,
  saveConfig,
} from "../../services/bynder";
import { insertImageFromUrl } from "../../services/insertImage";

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

const App: React.FC<{ title: string }> = ({ title }) => {
  const styles = useStyles();
  const [config, setConfig] = React.useState<BynderConfig | null>(loadConfig());
  const [domain, setDomain] = React.useState(config?.domain ?? "");
  const [token, setToken] = React.useState(config?.token ?? "");
  const [collectionId, setCollectionId] = React.useState(localStorage.getItem("bynder-collection") ?? "");
  const [assets, setAssets] = React.useState<BynderAsset[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [insertingId, setInsertingId] = React.useState<string | null>(null);
  const [error, setError] = React.useState<string | null>(null);
  const [info, setInfo] = React.useState<string | null>(null);

  const load = async () => {
    if (!config) return;
    setError(null);
    setInfo(null);
    setLoading(true);
    try {
      localStorage.setItem("bynder-collection", collectionId);
      const result = await fetchCollectionAssets(config, collectionId);
      setAssets(result);
      if (result.length === 0) setInfo("Ingen bilder funnet i denne samlingen.");
    } catch (e) {
      setError((e as Error).message);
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

  if (!config) {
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
            saveConfig(c);
            setConfig(c);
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
        <Button appearance="primary" disabled={!collectionId.trim() || loading} onClick={load}>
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
      <Button
        appearance="subtle"
        onClick={() => {
          clearConfig();
          setConfig(null);
          setAssets([]);
        }}
      >
        Bytt token / domene
      </Button>
    </div>
  );
};

export default App;
