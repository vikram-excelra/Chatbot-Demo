import * as React from "react";
import Header from "./Header";
import HeroList, { HeroListItem } from "./HeroList";
import TextInsertion from "./TextInsertion";
import { makeStyles } from "@fluentui/react-components";
import { Ribbon24Regular, LockOpen24Regular, DesignIdeas24Regular } from "@fluentui/react-icons";
import { insertText } from "../taskpane";

interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
  },
});

const App: React.FC<AppProps> = (props: AppProps) => {
  const styles = useStyles();
  // The list items are static and won't change at runtime,
  // so this should be an ordinary const, not a part of state.
  const listItems: HeroListItem[] = [
    {
      icon: <Ribbon24Regular />,
      primaryText: "Achieve more with Office integration",
    },
    {
      icon: <LockOpen24Regular />,
      primaryText: "Unlock features and functionality",
    },
    {
      icon: <DesignIdeas24Regular />,
      primaryText: "Create and visualize like a pro",
    },
  ];
  Office.actions.associate('myCustomFunction', myCustomFunction);

    function myCustomFunction(event) {
        // Your custom logic here, e.g., insert text, apply formatting, etc.
        Word.run(function (context) {
            const range = context.document.getSelection();
            range.insertText("Custom text from add-in!", Word.InsertLocation.after);
            return context.sync();
        }).catch(function (error) {
            console.log("Error: " + error);
        });

        // Indicate that the event has been handled
        event.completed();
    }

 const [copiedText, setCopiedText] = React.useState<string>("");

  React.useEffect(() => {
    function handleText(text: string) {
      console.log("Received text:", text);
      setCopiedText(text);
    }

    // 1) BroadcastChannel listener
    let bc: BroadcastChannel | null = null;
    if (typeof BroadcastChannel !== "undefined") {
      bc = new BroadcastChannel("contoso-copy-text");
      bc.onmessage = (ev) => {
        const text = ev.data && ev.data.text !== undefined ? ev.data.text : String(ev.data);
        handleText(text);
      };
    }

    // 2) storage event fallback
    const storageHandler = (e: StorageEvent) => {
      if (e.key === "contoso-copy-text" && e.newValue) {
        try {
          const payload = JSON.parse(e.newValue);
          handleText(payload.text || "");
        } catch (err) {
          console.error("Failed to parse storage payload:", err);
        }
      }
    };
    window.addEventListener("storage", storageHandler);

    // 3) load last value on startup
    try {
      const last = localStorage.getItem("contoso-copy-text");
      if (last) {
        const payload = JSON.parse(last);
        handleText(payload.text || "");
      }
    } catch (err) {
      console.error(err);
    }

    return () => {
      if (bc) bc.close();
      window.removeEventListener("storage", storageHandler);
    };
  }, []);
  return (
    <div className={styles.root}>
      <Header logo="assets/logo-filled.png" title={props.title} message="Welcome" />
      <HeroList message="Word plugin by Vikram Ramekar <br> Discover what this add-in can do for you today!" items={listItems} />
      <TextInsertion insertText={insertText} />
      <h3>Copied text below</h3><br/>
        {copiedText || "No text copied yet."}
    </div>
  );
};

export default App;
