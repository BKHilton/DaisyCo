import { getContext } from "@microsoft/power-apps/app";
import { useEffect, type ReactNode } from "react";

interface PowerProviderProps {
    children: ReactNode;
}

export default function PowerProvider({ children }: PowerProviderProps) {
    useEffect(() => {
        const initApp = async () => {
            try {
                await getContext();
                console.log("PowerProvider initialized successfully");
            } catch (error) {
                console.error("Error initializing PowerProvider:", error);
            }
        };
        void initApp();
    }, []);

    return <>{children}</>;
}