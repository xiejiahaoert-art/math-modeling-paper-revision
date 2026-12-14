s=jsondecode(fileread('spec.json'));
d=readmatrix('values.csv');
f=figure('Visible','off','Color','w','Units','centimeters','Position',[1 1 16 9]);
if strcmp(s.kind,'heatmap')
    imagesc(d(:,2:end)); axis xy; colorbar;
    xticks(1:size(d,2)-1); xticklabels(string(s.headers(2:end)));
    yticks(1:size(d,1)); yticklabels(string(s.ticks));
else
    hold on
    for i=2:size(d,2)
        plot(d(:,1),d(:,i),'LineWidth',1.1,'Color',s.colors{i-1});
    end
    legend(string(s.headers(2:end)),'Interpreter','none','Location','best');
end
xlabel(string(s.headers(1)),'Interpreter','none'); ylabel(s.ylabel,'Interpreter','none');
set(gca,'FontSize',9,'LineWidth',0.6);
savefig(f,'figure.fig'); exportgraphics(f,'figure.png','Resolution',350);
exportgraphics(f,'figure.pdf','ContentType','vector'); close(f);
