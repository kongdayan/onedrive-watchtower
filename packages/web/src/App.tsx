import { Card, CardContent, CardHeader, CardTitle } from '@/components/ui/card';

export function App() {
  return (
    <div className="flex h-full items-center justify-center p-6">
      <Card className="w-full max-w-md">
        <CardHeader>
          <CardTitle>Watchtower Foundation</CardTitle>
        </CardHeader>
        <CardContent className="text-sm text-muted-foreground">
          Initializing Tag Pulse &amp; Cloud Drive Watchtower...
        </CardContent>
      </Card>
    </div>
  );
}
